"""Offline LaTeX -> Word import. No TeX engine, shell or user filters."""
import json
import os
import queue
import re
import shutil
import subprocess
import tempfile
import threading
import zipfile
from pathlib import Path
from urllib.parse import unquote
from xml.dom import minidom
from xml.etree import ElementTree as ET

import profiles

HERE = Path(__file__).resolve().parent
INCLUDE = re.compile(r'\\(?:input|include)\s*\{([^{}]+)\}')
BIB = re.compile(r'\\(?:bibliography|addbibresource)(?:\s*\[[^]]*\])?\s*\{([^{}]+)\}')
IMAGE_TYPES = ('.png', '.jpg', '.jpeg')
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'


def find_pandoc():
    if os.name == 'nt':
        for var in ('LOCALAPPDATA', 'ProgramFiles', 'ProgramFiles(x86)'):
            if os.environ.get(var):
                exe = Path(os.environ[var]) / 'Pandoc' / 'pandoc.exe'
                if exe.is_file():
                    return str(exe)
        for directory in os.get_exec_path():
            if Path(directory).is_absolute() and not directory.startswith(('\\\\','//')):
                candidate=Path(directory)/'pandoc.exe'
                if candidate.is_file():
                    return str(candidate)
        return None
    return shutil.which('pandoc')


def local_file(path):
    if str(path).startswith(('\\\\', '//')):
        raise ValueError('Выберите файл на локальном диске.')
    return Path(path).resolve()


def resource(root, name, suffixes, folders=('',)):
    name = unquote(name.strip().strip('"')).replace('\\', '/')
    if not name or ':' in name or name.startswith('/') or '..' in name.split('/'):
        raise ValueError('Нужен относительный путь внутри проекта: '+name)
    for folder in folders:
        if ':' in folder or folder.startswith(('/', '\\')) or '..' in Path(folder).parts:
            raise ValueError('Проверьте путь папки рисунков.')
        for ext in (('',) if Path(name).suffix.lower() in suffixes else suffixes):
            f = (root / folder / (name+ext)).resolve()
            try:
                f.relative_to(root)
            except ValueError:
                raise ValueError('Файл за пределами проекта: '+name)
            if f.is_file() and f.suffix.lower() in suffixes:
                return f
    raise ValueError('Файл не найден или формат не поддерживается: '+name)


def read_project(main):
    root = main.parent
    total = 0

    def expand(path, stack):
        nonlocal total
        if path in stack or len(stack) >= 32:
            raise ValueError('Циклическое или слишком глубокое подключение: '+path.name)
        total += path.stat().st_size
        if total > 16000000:
            raise ValueError('Слишком большой объём исходного текста (более 16 МБ).')
        try:
            text = path.read_text(encoding='utf-8-sig')
        except UnicodeDecodeError:
            raise ValueError('Сохраните файл в UTF-8: '+path.name)
        def insert(m):
            child = resource(root, m[1], ('.tex',))
            return '\n'+expand(child, stack+(path,))+'\n'
        out = []
        verbatim = False
        for line in text.splitlines(keepends=True):
            if re.search(r'\\begin\{(?:verbatim\*?|lstlisting|minted)\}', line):
                verbatim = True
            if verbatim:
                out.append(line)
                if re.search(r'\\end\{(?:verbatim\*?|lstlisting|minted)\}', line):
                    verbatim = False
                continue
            code = re.split(r'(?<!\\)%',line,1)[0]
            out.append(INCLUDE.sub(insert,code)+line[len(code):])
        return ''.join(out)
    return expand(main, ())


def call(exe, work, args, data, warnings):
    proc = subprocess.run([exe]+args, input=data, cwd=work, stdout=subprocess.PIPE,
                          stderr=subprocess.PIPE, timeout=180, shell=False,
                          creationflags=getattr(subprocess,'CREATE_NO_WINDOW',0))
    log = proc.stderr.decode('utf-8','replace').strip()
    if proc.returncode:
        raise ValueError(log[:1600] or 'Ошибка Pandoc. Требуется Pandoc 3.x.')
    if log:
        warnings.append(log[:1800])
    return proc.stdout


def prepare(tree, root, work, folders, warnings):
    # Only ordinary author/title metadata may pass through to the writer.
    tree['meta'] = {k:v for k,v in tree['meta'].items()
                    if k in ('title','author','date','subtitle','abstract')}
    assets = {}
    cited = False

    def walk(node):
        nonlocal cited
        if isinstance(node,list):
            for x in node:
                walk(x)
        if not isinstance(node,dict):
            return
        kind = node.get('t')
        if kind == 'Image':
            dest = node['c'][-1]
            f = resource(root,dest[0],IMAGE_TYPES,folders)
            if f not in assets:
                name = 'figure%d%s' % (len(assets)+1, f.suffix.lower())
                with f.open('rb') as stream:
                    head=stream.read(8)
                if not (head.startswith(b'\xff\xd8\xff') or head==b'\x89PNG\r\n\x1a\n'):
                    raise ValueError('Ожидался PNG или JPEG: '+f.name)
                shutil.copyfile(f,work/name)
                assets[f]=name
            dest[0] = assets[f]
        elif kind == 'Cite':
            cited = True
            walk(node['c'][0])
            return
        elif kind in ('RawBlock','RawInline'):
            raw=node['c'][1].strip()
            if raw in (r'\maketitle',r'\printbibliography',r'\tableofcontents') or raw.startswith((r'\bibliographystyle',r'\graphicspath')):
                return
            marker = '⟦LaTeX: '+raw+'⟧'
            warnings.append('Проверьте команду '+raw[:75])
            if kind=='RawBlock':
                node.update(t='Para',c=[{'t':'Str','c':marker}])
            else:
                node.update(t='Str',c=marker)
            return
        for value in node.values():
            walk(value)
    walk(tree)
    return cited


def format_word(raw, cfg, warnings):
    doc=minidom.parseString(raw)
    def set_child(parent, name, values, before=()):
        elem=next((x for x in parent.childNodes if x.nodeName=='w:'+name),None)
        if elem is None:
            elem=doc.createElementNS(W,'w:'+name)
            sibling=next((x for x in parent.childNodes if x.nodeName in before),None)
            parent.insertBefore(elem,sibling)
        for k,v in values.items():
            elem.setAttributeNS(W,'w:'+k,str(v))
    for section in doc.getElementsByTagName('w:sectPr'):
        set_child(section,'pgSz',dict(w=11906,h=16838),('w:pgMar','w:cols','w:docGrid'))
        mar={k:round(cfg[k]*1440/2.54) for k in ('top','bottom','left','right')}
        set_child(section,'pgMar',dict(mar,header=708,footer=708,gutter=0),('w:cols','w:docGrid'))
    if cfg['indent'] is None:
        warnings.append('Отступ задан в знаках. Проверьте его отображение в Word.')
    for p in doc.getElementsByTagName('w:p'):
        style=p.getElementsByTagName('w:pStyle')
        if not style or style[0].getAttribute('w:val') not in ('BodyText','FirstParagraph','Normal'):
            continue
        if p.getElementsByTagName('w:drawing') or p.getElementsByTagName('m:oMathPara'):
            continue
        props=style[0].parentNode
        multiple=profiles.mode(cfg)=='multiple'
        set_child(props,'spacing',dict(before=0,after=0,line=round(cfg['line']*(240 if multiple else 20)),
                                       lineRule='auto' if multiple else 'exact'),('w:ind','w:jc','w:rPr'))
        indent=cfg['indent']
        set_child(props,'ind',dict(firstLineChars=500) if indent is None else dict(firstLine=round(indent*1440/2.54)),('w:jc','w:rPr'))
        if cfg['justify']:
            set_child(props,'jc',dict(val='both'),('w:rPr',))
        for run in p.getElementsByTagName('w:r'):
            if not run.getElementsByTagName('w:t'):continue
            props=next((n for n in run.childNodes if n.nodeName=='w:rPr'),None)
            if props is None:
                props=doc.createElementNS(W,'w:rPr')
                run.insertBefore(props,run.firstChild)
            if props.getElementsByTagName('w:rStyle'):continue
            if cfg['font']:
                set_child(props,'rFonts',dict(ascii=cfg['font'],hAnsi=cfg['font']),('w:b','w:i','w:sz','w:u'))
            set_child(props,'sz',dict(val=round(cfg['size']*2)),('w:u','w:vertAlign','w:lang'))
    result=doc.toxml(encoding='utf-8')
    doc.unlink()
    return result


def convert(source, output, bib=None, profile=None, executable=None):
    main=local_file(source)
    result=local_file(output)
    if main.suffix.lower()!='.tex' or result.suffix.lower()!='.docx':
        raise ValueError('Выберите исходный TEX и новый файл DOCX.')
    if result.exists():raise FileExistsError('Выберите новое имя. Существующий файл сохранён.')
    exe=executable or find_pandoc()
    if not exe:raise ValueError('Установите Pandoc 3.x и перезапустите программу или выберите pandoc.exe.')
    if profile is not None:profiles.validate(profile)
    warnings=[]
    text=read_project(main)
    code=re.sub(r'(?<!\\)%[^\n]*','',text)
    folders=['']
    for group in re.findall(r'\\graphicspath\s*\{((?:\s*\{[^{}]*\}\s*)+)\}',code):
        folders.extend(re.findall(r'\{([^{}]+)\}',group))
    if re.search(r'\\(?:ref|eqref|pageref|autoref|label)\b',code):
        warnings.append('Проверьте перекрёстные ссылки и нумерацию после переноса.')
    if re.search(r'\\begin\{(?:tikzpicture|picture|pgfplots|axis)\}',code):
        warnings.append('Для TikZ и графиков лучше использовать экспорт в PNG.')
    with tempfile.TemporaryDirectory(prefix='auditor-') as name:
        work=Path(name)
        tree=json.loads(call(exe,work,['--sandbox','--from=latex+raw_tex','--to=json'],text.encode(),warnings))
        cited=prepare(tree,main.parent,work,folders,warnings)
        args=['--from=json','--to=docx','--output=out.docx','--metadata=lang:ru-RU']
        if r'\tableofcontents' in code:args.append('--toc')
        if cited:
            files=[local_file(bib)] if bib else [resource(main.parent,n,('.bib',)) for group in BIB.findall(code) for n in group.split(',')]
            if not files:
                raise ValueError('Есть ссылки на источники. Выберите соответствующий файл .bib.')
            args.extend(['--citeproc','--metadata=reference-section-title:Список литературы'])
            for j,f in enumerate(dict.fromkeys(files)):
                if f.suffix.lower()!='.bib':raise ValueError('Нужен файл .bib.')
                target='refs%d.bib'%j
                shutil.copyfile(f,work/target)
                args.append('--bibliography='+target)
            warnings.append('Библиография оформлена Pandoc. Проверьте стиль цитирования. Живых полей Mendeley нет.')
        call(exe,work,args,json.dumps(tree,ensure_ascii=False).encode(),warnings)
        temp=work/'final.docx'
        with zipfile.ZipFile(work/'out.docx') as src,zipfile.ZipFile(temp,'w') as dest:
            for info in src.infolist():
                raw=src.read(info)
                if info.filename=='word/document.xml':
                    if profile:raw=format_word(raw,profile,warnings)
                    xml=ET.fromstring(raw)
                dest.writestr(info,raw)
        with temp.open('rb') as src,result.open('xb') as dest:
            shutil.copyfileobj(src,dest)
    return dict(formulas=len(xml.findall('.//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath')),
                tables=len(xml.findall('.//{'+W+'}tbl')),images=len(xml.findall('.//{'+W+'}drawing')),
                warnings=list(dict.fromkeys(warnings)))


def dialog(parent=None,on_ready=None):
    import tkinter as tk
    from tkinter import ttk,filedialog,messagebox
    from tkinter.scrolledtext import ScrolledText
    root=tk.Toplevel(parent) if parent else tk.Tk()
    root.title('Аудитор • LaTeX → Word')
    box=ttk.Frame(root,padding=16)
    box.pack(fill='both',expand=True)
    box.columnconfigure(1,weight=1)
    ttk.Label(box,text='Перенос из LaTeX в Word',font=('Segoe UI',15,'bold'),foreground='#155960').grid(row=0,column=0,columnspan=3,sticky='w')
    ttk.Label(box,text='Для проекта Overleaf распакуйте ZIP и выберите главный .tex. Исходники останутся без изменений.',wraplength=605).grid(row=1,column=0,columnspan=3,sticky='w',pady=8)
    def field(row,label,ext,initial=''):
        value=tk.StringVar(root,value=initial)
        def pick():
            if ext=='docx':
                name=filedialog.asksaveasfilename(parent=root,defaultextension='.docx',filetypes=[('Word','*.docx')])
            else:
                name=filedialog.askopenfilename(parent=root,filetypes=[(ext.upper(),'*.'+ext)])
            if name:
                value.set(name)
                if ext=='tex':
                    output.set(str(Path(name).with_name(Path(name).stem+'_Word.docx')))
                    library.set('')
        ttk.Label(box,text=label).grid(row=row,column=0,sticky='w')
        ttk.Entry(box,textvariable=value,width=51).grid(row=row,column=1,sticky='ew',padx=6,pady=4)
        ttk.Button(box,text='Выбрать…',command=pick).grid(row=row,column=2)
        return value
    source=field(2,'Главный файл','tex')
    library=field(3,'База .bib (авто)','bib')
    output=field(4,'Новый документ','docx')
    engine=field(5,'Pandoc 3.x','exe',find_pandoc() or '')
    use=tk.BooleanVar(root,value=True)
    try:profile=profiles.active()
    except Exception:profile=None;use.set(False)
    choice=ttk.Checkbutton(box,text='Поля и основной текст по профилю «'+(profile['name'] if profile else 'недоступен')+'»',variable=use)
    choice.grid(row=6,column=0,columnspan=3,sticky='w',pady=6)
    if not profile:choice.configure(state='disabled')
    info=ScrolledText(box,height=9,width=72,wrap='word',font=('Segoe UI',10))
    info.grid(row=7,column=0,columnspan=3,sticky='nsew')
    box.rowconfigure(7,weight=1)
    def show(s):
        info.configure(state='normal');info.delete('1.0','end');info.insert('end',s);info.configure(state='disabled')
    show(('Pandoc найден.' if engine.get() else 'Нужен Pandoc 3.x. Установите с pandoc.org/installing.html или выберите pandoc.exe.')+
         '\n\nПоддерживаются UTF-8, подключаемые главы, PNG, JPEG и BibTeX. Внешние рисунки по URL не загружаются. Проверьте нумерацию и сложные формулы в Word.')
    actions=ttk.Frame(box);actions.grid(row=8,column=0,columnspan=3,sticky='ew',pady=8)
    completed=[]
    def open_result():
        if completed:
            try:os.startfile(str(completed[0]))
            except Exception as e:messagebox.showerror('Открытие DOCX',str(e),parent=root)
    def begin():
        args=(source.get().strip(),output.get().strip(),library.get().strip() or None,
              profile if use.get() else None,engine.get().strip() or None)
        if not args[0] or not args[1]:
            show('Выберите исходный .tex и имя нового .docx.');return
        if args[4] and (not Path(args[4]).is_absolute() or not Path(args[4]).is_file() or
                        (os.name=='nt' and Path(args[4]).name.lower()!='pandoc.exe')):
            show('Проверьте путь к pandoc.exe.');return
        completed.clear();start.configure(state='disabled');open_btn.configure(state='disabled')
        show('Идёт преобразование…')
        result=queue.Queue()
        def worker():
            try:result.put((True,convert(*args)))
            except Exception as exc:result.put((False,str(exc)))
        def poll():
            if result.empty():root.after(150,poll);return
            ok,data=result.get();start.configure(state='normal')
            if not ok:show('Не удалось создать DOCX.\n'+data);return
            completed.append(Path(args[1]).resolve())
            show(f'Готово • {completed[0]}\nФормул — {data["formulas"]}, таблиц — {data["tables"]}, рисунков — {data["images"]}.\n\n'+'\n'.join(data['warnings']))
            if os.name=='nt':open_btn.configure(state='normal')
            if on_ready:on_ready(str(completed[0]))
        threading.Thread(target=worker,daemon=True).start();poll()
    start=ttk.Button(actions,text='Создать DOCX',command=begin);start.pack(side='left')
    open_btn=ttk.Button(actions,text='Открыть результат',command=open_result,state='disabled')
    open_btn.pack(side='left',padx=8)
    def close():
        if 'disabled' not in start.state():root.destroy()
        else:show('Дождитесь окончания преобразования.')
    root.protocol('WM_DELETE_WINDOW',close)
    if parent:root.transient(parent)
    else:root.mainloop()


if __name__=='__main__':
    dialog()
