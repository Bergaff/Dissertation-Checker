"""Install only for the current Windows user. No downloads or Office policy edits."""
from pathlib import Path
import sys, os, shutil, subprocess, tempfile, base64, json
ROOT=Path(__file__).resolve().parent
CLSID='{847F3312-79C9-49F2-94F3-0DFD4749F43B}'
PROG='DissertationAuditor.Word'
KEYS=[r'Software\Microsoft\Office\Word\Addins'+'\\'+PROG,
      r'Software\Classes'+'\\'+PROG,
      r'Software\Classes\CLSID'+'\\'+CLSID]
ASSEMBLY='DissertationAuditor, Version=1.8.1.0, Culture=neutral, PublicKeyToken=null'
def bridge_test(folder):
    data=b''.join(base64.b64encode(str(ROOT/f).encode())+b'\n' for f in ('Demo.docx','Demo_abstract.docx'))
    out=subprocess.check_output([sys.executable,'-E','-s','-B',str(folder/'word_bridge.py')],input=data,cwd=str(folder))
    return [[base64.b64decode(x,validate=True).decode('utf-8') for x in line.split(b'\t')] for line in out.splitlines()]

def register(dll,remove=False):
    import winreg as w
    def delete(path):
        try:
            with w.OpenKey(w.HKEY_CURRENT_USER,path,0,w.KEY_READ|view) as key:
                children=[w.EnumKey(key,i) for i in range(w.QueryInfoKey(key)[0])]
            for child in children:delete(path+'\\'+child)
            w.DeleteKeyEx(w.HKEY_CURRENT_USER,path,view,0)
        except FileNotFoundError:pass
    def put(path,values):
        with w.CreateKeyEx(w.HKEY_CURRENT_USER,path,0,w.KEY_WRITE|view) as key:
            for name,value in values.items():
                w.SetValueEx(key,name,0,w.REG_DWORD if isinstance(value,int) else w.REG_SZ,value)
    for view in (w.KEY_WOW64_32KEY,w.KEY_WOW64_64KEY):
        if remove:
            for path in KEYS:delete(path)
            continue
        word,prog,cls=KEYS
        put(prog,{'':'Dissertation Auditor'})
        put(prog+r'\CLSID',{'':CLSID})
        put(cls,{'':'DissertationAuditor.Connect'})
        put(cls+r'\ProgId',{'':PROG})
        server=cls+r'\InprocServer32'
        data=dict(Class='DissertationAuditor.Connect',Assembly=ASSEMBLY,RuntimeVersion='v4.0.30319',CodeBase=dll.as_uri())
        put(server,dict(data,ThreadingModel='Both',**{'':'mscoree.dll'}))
        put(server+r'\1.8.1.0',data)
        put(word,dict(FriendlyName='Dissertation Auditor',Description='Локальная проверка DOCX',LoadBehavior=3))
def main():
    if os.name!='nt':raise RuntimeError('Требуется Windows.')
    import tkinter
    target=Path(os.environ['LOCALAPPDATA'])/'DissertationAuditor'/'Word13'
    dll=target/'DissertationAuditor.dll'
    running=subprocess.check_output(['tasklist.exe','/FI','IMAGENAME eq WINWORD.EXE','/FO','CSV'],cwd=os.environ['SystemRoot'])
    if b'WINWORD.EXE' in running.upper():raise RuntimeError('Закройте все окна Word и повторите.')
    if '--remove' in sys.argv:
        register(dll,True)
        print('Надстройка отключена и удалена из реестра. Локальная папка сохранена:',target)
        return
    compiler=Path(os.environ['SystemRoot'])/'Microsoft.NET'/'Framework'/'v4.0.30319'/'csc.exe'
    if not compiler.exists():raise RuntimeError('Не найден компилятор .NET Framework 4.x (csc.exe).')
    with tempfile.TemporaryDirectory() as tmp:
        stage=Path(tmp)
        for file in ['structure.py','latex_import.py','mendeley.py','profiles.py','RU_GOST.json','word_bridge.py','core.py','auditor.py','START.bat','Addin.cs']:
            shutil.copyfile(ROOT/file,stage/file)
        (stage/'python.txt').write_text(sys.executable,encoding='utf-8')
        subprocess.run([str(compiler),'/nologo','/codepage:65001','/target:library','/platform:anycpu',
          '/reference:System.Windows.Forms.dll','/reference:System.Drawing.dll','/reference:System.Core.dll',
          '/reference:Microsoft.CSharp.dll','/out:DissertationAuditor.dll','Addin.cs'],cwd=tmp,check=True)
        subprocess.run([str(compiler),'/nologo','/codepage:65001','/target:exe',
                        '/reference:DissertationAuditor.dll','/reference:System.Xml.dll',
                        '/out:CheckBuild.exe',str(ROOT/'CheckBuild.cs')],cwd=tmp,check=True)
        subprocess.run([str(stage/'CheckBuild.exe')],cwd=tmp,check=True)
        (stage/'CheckBuild.exe').unlink()
        rows=bridge_test(stage)
        if not rows or any(len(r)!=4 for r in rows) or not any(r[0]=='Автореферат' for r in rows):
            raise RuntimeError('Проверка демонстрационных данных не пройдена.')
        print('Модуль проверки работает. Замечаний на демофайлах:',len(rows))
        target.mkdir(parents=True,exist_ok=True)
        for f in stage.iterdir():
            if f.is_file():shutil.copyfile(f,target/f.name)
        if (ROOT/'settings.json').exists() and not (target/'settings.json').exists():
            shutil.copyfile(ROOT/'settings.json',target/'settings.json')
    register(dll)
    print('Регистрация завершена. Откройте Demo.docx в Word и найдите вкладку «Аудитор».')
    print('Папка:',target)
if __name__=='__main__':
    try:main()
    except Exception as e:
        print('Ошибка:',e)
        sys.exit(1)
