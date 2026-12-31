"""Install only for the current Windows user. No downloads or Office policy edits."""
from pathlib import Path
import sys, os, shutil, subprocess, tempfile, base64, csv, re
ROOT=Path(__file__).resolve().parent
CLSID='{847F3312-79C9-49F2-94F3-0DFD4749F43B}'
PROG='DissertationAuditor.Word'
KEYS=[r'Software\Microsoft\Office\Word\Addins'+'\\'+PROG,
      r'Software\Classes'+'\\'+PROG,
      r'Software\Classes\CLSID'+'\\'+CLSID]
ASSEMBLY='DissertationAuditor, Version=1.9.1.0, Culture=neutral, PublicKeyToken=null'
def bridge_test(folder):
    data=b''.join(base64.b64encode(str(ROOT/f).encode())+b'\n' for f in ('Demo.docx','Demo_abstract.docx'))
    out=subprocess.check_output([sys.executable,'-E','-s','-B',str(folder/'word_bridge.py')],input=data,cwd=str(folder))
    return [[base64.b64decode(x,validate=True).decode('utf-8') for x in line.split(b'\t')] for line in out.splitlines()]

def verify_registration(w,server,view,data,delete):
    # Remove only legacy version records belonging to this COM class.
    version=data['Assembly'].split('Version=')[1].split(',')[0]
    with w.OpenKey(w.HKEY_CURRENT_USER,server,0,w.KEY_READ|view) as key:
        names=[w.EnumKey(key,i) for i in range(w.QueryInfoKey(key)[0])]
    for name in names:
        if name==version or not re.fullmatch(r'\d+\.\d+\.\d+\.\d+',name):continue
        path=server+'\\'+name
        try:
            with w.OpenKey(w.HKEY_CURRENT_USER,path,0,w.KEY_READ|view) as key:
                owned=(w.QueryValueEx(key,'Class')[0]==data['Class'] and
                       w.QueryValueEx(key,'Assembly')[0].startswith('DissertationAuditor, Version='))
            if owned:delete(path)
        except FileNotFoundError:continue
    for path in (server,server+'\\'+version):
        with w.OpenKey(w.HKEY_CURRENT_USER,path,0,w.KEY_READ|view) as key:
            if any(w.QueryValueEx(key,k)[0]!=v for k,v in data.items()):
                raise RuntimeError('Не удалось подтвердить регистрацию новой версии надстройки.')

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
        put(server+r'\1.9.1.0',data)
        verify_registration(w,server,view,data,delete)
        put(word,dict(FriendlyName='Dissertation Auditor',Description='Локальная проверка DOCX',LoadBehavior=3))
def word_pids():
    # Informational only. A Word process may belong to a different session.
    try:
        exe=Path(os.environ['SystemRoot'])/'System32'/'tasklist.exe'
        data=subprocess.check_output([str(exe),'/FI','IMAGENAME eq WINWORD.EXE','/FO','CSV','/NH'],
                                     timeout=5,stderr=subprocess.DEVNULL)
        return [row[1] for row in csv.reader(data.decode('ascii','replace').splitlines())
                if len(row)>1 and row[0].upper()=='WINWORD.EXE' and row[1].isdigit()]
    except (OSError,subprocess.SubprocessError,csv.Error,KeyError):
        return []

def install_build(stage,target):
    # Never overwrite binaries or scripts in use, even on a same-version reinstall.
    builds=target/'builds'
    builds.mkdir(parents=True,exist_ok=True)
    folder=Path(tempfile.mkdtemp(prefix='1.9.1-',dir=str(builds)))
    try:
        for f in stage.iterdir():
            if f.is_file():shutil.copyfile(f,folder/f.name)
        if (ROOT/'settings.json').exists() and not (target/'settings.json').exists():
            shutil.copyfile(ROOT/'settings.json',target/'settings.json')
    except Exception:
        shutil.rmtree(folder,ignore_errors=True)
        raise
    return folder/'DissertationAuditor.dll'

def main():
    if os.name!='nt':raise RuntimeError('Требуется Windows.')
    import tkinter
    target=Path(os.environ['LOCALAPPDATA'])/'DissertationAuditor'/'Word13'
    dll=target/'DissertationAuditor.dll'
    pids=word_pids()
    if pids:
        print('Обнаружен WINWORD.EXE (PID '+', '.join(pids)+'). Установка продолжится без закрытия процессов.')
        print('Изменения вступят в силу при следующем запуске Word. Если версия не обновится, сохраните работу и перезагрузите компьютер.')
    if '--remove' in sys.argv:
        register(dll,True)
        print('Надстройка отключена и удалена из реестра. Локальная папка сохранена:',target)
        return
    compiler=Path(os.environ['SystemRoot'])/'Microsoft.NET'/'Framework'/'v4.0.30319'/'csc.exe'
    if not compiler.exists():raise RuntimeError('Не найден компилятор .NET Framework 4.x (csc.exe).')
    with tempfile.TemporaryDirectory() as tmp:
        stage=Path(tmp)
        for file in ['hidden.py','structure.py','latex_import.py','mendeley.py','profiles.py','RU_GOST.json','word_bridge.py','core.py','auditor.py','START.bat','Addin.cs']:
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
        dll=install_build(stage,target)
    register(dll)
    print('Регистрация 1.9.1 проверена. Перезапустите Word. В окне «Замечания» должна быть версия 1.9.1.')
    print('Папка надстройки:',dll.parent)
if __name__=='__main__':
    try:main()
    except Exception as e:
        print('Ошибка:',e)
        sys.exit(1)
