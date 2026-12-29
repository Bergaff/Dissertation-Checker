import json, os, re, tempfile, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

def data_dir(folder):
    # Installed builds share the original Word13 settings and personal profiles.
    if folder.parent.name=='builds' and folder.parent.parent.name=='Word13':
        return folder.parent.parent
    return folder

BASE=data_dir(Path(__file__).resolve().parent)
ACTIVE=BASE/'active_profile.json'
BY=dict(country='BY',name='Беларусь • ВАК 22.08.2022',font='Times New Roman',size_min=14,size=14,line=18,indent=1.25,left=3,right=1.5,top=2,bottom=2,justify=True,
        headings=['Содержание','Введение','Общая характеристика работы','Заключение','Список использованных источников','Библиографический список','Список публикаций соискателя ученой степени','Основные научные результаты диссертации','Рекомендации по практическому использованию результатов'])
RU=dict(country='RU',name='Россия • ГОСТ Р 7.0.11-2011',font='',size_min=12,size=14,line=1.5,indent=None,left=2.5,right=1,top=2,bottom=2,justify=False,headings=['Оглавление','Введение','Заключение','Список литературы'])
LABELS=dict(name='Название',font='Гарнитура (можно оставить пустой)',size_min='Минимум, пт',size='Максимум, пт',line='Интервал',indent='Отступ, см',left='Слева, см',right='Справа, см',top='Сверху, см',bottom='Снизу, см',headings='Заголовки через точку с запятой')
MODES={'multiple':'Множитель','exact':'Точно, пт','either':'Одинарный или точно, пт'}
CUSTOM=dict(RU,country='CUSTOM',name='Свой шаблон',indent=1.25,headings=['Введение','Заключение'])
BASES={'BY':BY,'RU':RU,'CUSTOM':CUSTOM}
LABELS.update(justify='По ширине',line_mode='Режим интервала')
def mode(p):
    return p.get('line_mode','either' if p['country']=='BY' else 'multiple')

def validate(p):
    if not isinstance(p,dict) or set(p)-{'line_mode'}!=set(RU) or not isinstance(p['country'],str) or p['country'] not in BASES or not isinstance(mode(p),str) or mode(p) not in MODES:
        raise ValueError('Неверная схема профиля. Используйте шаблон RU_GOST.json.')
    for k in ('font','name'):
        if not isinstance(p[k],str) or len(p[k])>100 or (p[k] and not p[k].isprintable()):raise ValueError(LABELS[k])
    if not p['name'].strip() or type(p['justify'])!=bool:raise ValueError('Проверьте название и выравнивание.')
    if not isinstance(p['headings'],list) or not 1<=len(p['headings'])<=40 or not all(isinstance(t,str) and t.strip() and len(t)<=180 and t.isprintable() for t in p['headings']):raise ValueError('Проверьте заголовки.')
    for k in ('size_min','size','left','right','top','bottom','line','indent'):
        x=p[k]
        if x is None and k=='indent' and p['country']!='BY':continue
        lo,hi=(1,100) if k.startswith('size') else ((0.5,5 if mode(p)=='multiple' else 100) if k=='line' else (0,10))
        if type(x) not in (int,float) or not lo<=x<=hi:raise ValueError(f'{LABELS[k]} — допустимо от {lo} до {hi}')
    if p['size_min']>p['size']:raise ValueError('Минимальный кегль превышает максимальный.')
    return p

def read_profile(path):
    if path.stat().st_size>65536:raise ValueError('Профиль больше 64 КБ')
    return validate(json.loads(path.read_text(encoding='utf-8-sig')))
def active():
    return read_profile(ACTIVE) if ACTIVE.exists() else BY.copy()
def write_json(path,p):
    text=json.dumps(validate(p),ensure_ascii=False,indent=2)
    with tempfile.NamedTemporaryFile(mode='w',encoding='utf8',dir=path.parent,delete=False) as f:f.write(text)
    try:os.replace(f.name,path)
    finally:
        if os.path.exists(f.name):os.unlink(f.name)

def save(p):
    write_json(ACTIVE,p)

def stored():
    return (BASE/'my_profiles').glob('*.json')

def store_profile(p,overwrite=False):
    import hashlib
    validate(p)
    name=p['name'].strip().casefold()
    if name in {b['name'].casefold() for b in BASES.values()}:
        raise ValueError('Введите своё название. Встроенные шаблоны защищены.')
    folder=BASE/'my_profiles'
    folder.mkdir(exist_ok=True)
    file=folder/(hashlib.sha256(name.encode()).hexdigest()+'.json')
    if file.exists() and not overwrite:raise FileExistsError(p['name'])
    write_json(file,p)
    return file

def config(p,disabled):
    cfg=dict(validate(p),disabled=list(disabled))
    if p['country']!='BY':
        for cat in ['Объём (ручная проверка)','Публикации автора','Главы и выводы']:
            if cat not in cfg['disabled']:cfg['disabled'].append(cat)
    return cfg

def document_text(path):
    if path.suffix.lower()=='.docx':
        w='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        with zipfile.ZipFile(path) as z:
            if z.getinfo('word/document.xml').file_size>8000000:raise ValueError('Слишком большой документ требований.')
            root=ET.fromstring(z.read('word/document.xml'))
        def cell(node):
            return ''.join(t.text or '' for t in node.iter(w+'t'))
        lines=[]
        for node in root.iter(w+'body'):
            for block in node:
                if block.tag==w+'tbl':
                    lines.extend(' '.join(cell(c) for c in row.findall(w+'tc')) for row in block.iter(w+'tr'))
                else:lines.extend(cell(p) for p in block.iter(w+'p'))
        text='\n'.join(lines)
    elif path.suffix.lower()=='.pdf':
        try:from pypdf import PdfReader
        except ImportError:
            raise ValueError('Для PDF нужен pypdf в Python аудитора. Можно скопировать текст из PDF и выбрать «Вставить текст».')
        if path.stat().st_size>20000000:raise ValueError('Для большого PDF вставьте нужный фрагмент вручную.')
        reader=PdfReader(str(path))
        if len(reader.pages)>200:raise ValueError('Более 200 страниц. Вставьте нужный фрагмент.')
        text='\n'.join(page.extract_text() or '' for page in reader.pages)
        if not text.strip():raise ValueError('Нет текстового слоя. Для скана требуется распознавание текста.')
    elif path.suffix.lower()=='.txt' and path.stat().st_size<=2000000:
        try:text=path.read_text(encoding='utf-8-sig')
        except UnicodeDecodeError:text=path.read_text(encoding='cp1251')
    else:raise ValueError('Выберите DOCX, PDF или TXT (TXT до 2 МБ).')
    return text

def extract(text):
    if len(text)>2000000:raise ValueError('Вставьте фрагмент до 2 млн символов.')
    options={}
    def add(k,v):
        options.setdefault(k,{})[v]=original.strip()[:160]
    def number(x):return float(x.replace(',','.'))
    for original in text.splitlines():
        t=' '.join(original.lower().replace('ё','е').split())
        t=re.sub(r'\b(слева|справа|сверху|снизу)\b',lambda m:dict(слева='левое',справа='правое',сверху='верхнее',снизу='нижнее')[m[1]],t)
        if re.search(r'выравнивание\s*[:–—-]?\s*по ширине',t):add('justify',True)
        for m in re.finditer(r'интервал\w*\s*[:=–—-]?\s*(?:точно|фиксированный)?\s*(\d+(?:[.,]\d+)?)\s*(?:пт|пункт\w*)\b',t):
            add('line',('exact',number(m[1])))
        for m in re.finditer(r'\b(полуторный|одинарный|двойной)\s+(?:межстрочный\s+)?интервал\b',t):
            add('line',('multiple',{'полуторный':1.5,'одинарный':1,'двойной':2}[m[1]]))
        for k,pat in [('left','лев'),('right','прав'),('top','верхн'),('bottom','нижн'),('indent',r'абзацн\w*\s+отступ|красная строка')]:
            for m in re.finditer(r'\b(?:'+pat+r')\w*(?:\s+пол[ея])?\s*(?:равен|составляет)?\s*[:=–—-]?\s*(\d+(?:[.,]\d+)?)\s*(мм|см)\b',t):
                add(k,number(m[1])/(10 if m[2]=='мм' else 1))
        for m in re.finditer(r'(?:кегл\w*|размер\w*\s+шрифта|шрифт\w*)\s*[:=–—-]?\s*(\d{1,2})(?:\s*[-–—]\s*(\d{1,2}))?\s*(?:пт|пункт\w*|pt)\b',t):
            add('size_min',int(m[1]));add('size',int(m[2] or m[1]))
        for m in re.finditer(r'\b(?:кегль|размер шрифта|шрифт)\s*[:=–—-]?\s*(?:(?:times new roman|arial|calibri)[ ,–—-]+)?(\d{2})(?![\d–—-])(?:\s*(?:пт|пункт\w*|pt))?(?=\s*[,.;]|$)',t):
            add('size_min',int(m[1]));add('size',int(m[1]))
        for font in ['Times New Roman','Arial','Calibri']:
            if font.lower() in t:add('font',font)
        for m in re.finditer(r'(?:межстрочн\w*\s+)?интервал\w*\s*[:=–—-]?\s*(полуторн\w*|одинарн\w*|двойн\w*|[12](?:[.,]\d+)?)\b(?!\s*(?:пт|пункт))',t):
            x=m[1];add('line',('multiple',number(x) if x[0].isdigit() else (1.5 if x.startswith('пол') else 1 if x.startswith('од') else 2)))
        if re.search(r'через полтора интервала',t):add('line',('multiple',1.5))

    if not options:raise ValueError('Параметры не распознаны. Вставьте другой фрагмент или измените поля вручную.')
    return options

def parse_text(path):
    options=extract(document_text(path))
    found={k:next(iter(v)) for k,v in options.items() if len(v)==1}
    if 'line' in found:
        style,found['line']=found['line']
        if style=='exact':found['line_mode']=style
    return found,set(options)-set(found)

def merge(base,selected):
    result=dict(base)
    for k,v in selected.items():
        if k=='line':result['line_mode'],result['line']=v
        else:result[k]=v
    return validate(result)

def display(k,v):
    if k=='line':return f'{MODES[v[0]]}  {v[1]:g}'
    if isinstance(v,bool):return 'Да' if v else 'Нет'
    if v is None:return '5 знаков'
    return str(v) or 'Любая'

def editor(parent=None):
    win=tk.Toplevel(parent) if parent else tk.Tk()
    win.title('Dissertation Auditor  •  Требования')
    frame=ttk.Frame(win,padding=14)
    frame.pack(fill='both',expand=True)
    state={}
    presets={}
    chosen=tk.StringVar(win)
    notice=tk.StringVar(win)
    entries={}
    align=tk.BooleanVar(win)
    spacing=tk.StringVar(win)
    def button(box,label,fn):
        b=ttk.Button(box,text=label,command=fn)
        b.pack(side='left',padx=3,pady=3)
        return b
    def error(exc):messagebox.showerror('Требования',str(exc),parent=win)
    def safe(fn):
        def run():
            try:fn()
            except Exception as exc:error(exc)
        return run

    ttk.Label(frame,text='Профили требований',font=('Segoe UI',15,'bold'),foreground='#155960').pack(anchor='w')
    bar=ttk.Frame(frame);bar.pack(fill='x')
    selector=ttk.Combobox(bar,textvariable=chosen,state='readonly',width=43)
    selector.pack(side='left',fill='x',expand=True)
    button(bar,'Создать копию',lambda:duplicate())
    button(bar,'Отменить правки',lambda:fill(state['base']))
    imports=ttk.Frame(frame);imports.pack(fill='x',pady=4)
    button(imports,'Импорт файла…',safe(lambda:load()))
    button(imports,'Вставить текст…',lambda:paste())
    button(imports,'Экспорт JSON…',safe(lambda:export()))
    ttk.Label(frame,text='Название профиля').pack(anchor='w')
    entries['name']=ttk.Entry(frame);entries['name'].pack(fill='x',pady=(0,8))
    tabs=ttk.Notebook(frame);tabs.pack(fill='both',expand=True)
    fmt=ttk.Frame(tabs,padding=10)
    sec=ttk.Frame(tabs,padding=10)
    tabs.add(fmt,text='Оформление')
    tabs.add(sec,text='Обязательные заголовки')
    for col in (1,3):fmt.columnconfigure(col,weight=1)
    for i,k in enumerate(('font','indent','size_min','size','line_mode','line','left','right','top','bottom')):
        row,side=divmod(i,2)
        label={'font':'Гарнитура','line_mode':'Тип интервала','line':'Значение'}.get(k,LABELS[k])
        ttk.Label(fmt,text=label).grid(row=row,column=side*2,sticky='w',padx=4,pady=6)
        if k=='line_mode':
            e=ttk.Combobox(fmt,textvariable=spacing,values=list(MODES.values()),state='readonly',width=25)
        else:
            e=ttk.Entry(fmt,width=20);entries[k]=e
        e.grid(row=row,column=side*2+1,sticky='ew',padx=4)
    ttk.Checkbutton(fmt,text='Проверять выравнивание по ширине',variable=align).grid(row=5,column=0,columnspan=4,sticky='w')
    ttk.Label(fmt,text='Пустая гарнитура отключает её проверку. Введите одинаковые границы для точного кегля.\nВ России и своём шаблоне пустой отступ означает 5 знаков.').grid(row=6,column=0,columnspan=4,sticky='w',pady=4)
    ttk.Label(sec,text='Один заголовок на строку. Можно добавлять, удалять и переименовывать разделы.').pack(anchor='w')
    from tkinter.scrolledtext import ScrolledText
    headings=ScrolledText(sec,height=9,width=60,wrap='word',font=('Segoe UI',10))
    headings.pack(fill='both',expand=True)
    ttk.Label(frame,textvariable=notice,wraplength=620,foreground='#155960').pack(anchor='w',pady=6)
    bottom=ttk.Frame(frame);bottom.pack(fill='x')
    button(bottom,'Сохранить и применить',safe(lambda:commit(True)))
    button(bottom,'Сохранить в «Мои профили»',safe(lambda:commit(False)))
    button(bottom,'Закрыть',lambda:close())

    def reload_list():
        presets.clear()
        for p in BASES.values():presets[p['name']]=p
        for file in sorted(stored()):
            try:
                p=read_profile(file)
                presets['Мои • '+p['name']]=p
            except (OSError,ValueError):continue
        selector.configure(values=list(presets))
    def fill(p):
        state['base']=p.copy()
        key=next((k for k,v in presets.items() if p==v),'Текущий • '+p['name'])
        chosen.set(key)
        state['snapshot_key']=key
        for k,e in entries.items():
            e.delete(0,'end');e.insert(0,'' if p[k] is None else str(p[k]))
        spacing.set(MODES[mode(p)]);align.set(p['justify'])
        headings.delete('1.0','end');headings.insert('1.0','\n'.join(p['headings']))
        notice.set('Основа — '+BASES[p['country']]['name']+'. Изменения действуют после применения и повторной проверки.')
        state['snapshot']=snapshot()
    def snapshot():
        return ([e.get() for e in entries.values()],spacing.get(),align.get(),headings.get('1.0','end-1c'))
    def confirm():
        return state.get('snapshot')==snapshot() or messagebox.askyesno('Требования','Отменить несохранённые изменения?',parent=win)
    def switch(event):
        key=chosen.get()
        if confirm():fill(presets[key])
        else:chosen.set(state['snapshot_key'])
    def close():
        if confirm():win.destroy()
    def capture():
        p={'country':state['base']['country'],'justify':align.get(),
           'headings':[t.strip() for t in headings.get('1.0','end').splitlines() if t.strip()]}
        for k,e in entries.items():
            v=e.get().strip()
            if k in ('font','name'):p[k]=v
            elif k=='indent' and not v:p[k]=None
            else:
                try:p[k]=float(v.replace(',','.'))
                except ValueError:raise ValueError('Укажите число для поля «'+LABELS[k]+'».')
        selected=next(k for k,v in MODES.items() if v==spacing.get())
        if selected!=mode(p):p['line_mode']=selected
        return validate(p)
    def duplicate():
        name=entries['name']
        old=name.get()
        existing={p['name'].casefold() for p in presets.values()}
        new=('Копия • '+old)[:100]
        n=2
        while new.casefold() in existing:
            new=(f'Копия {n} • '+old)[:100]
            n+=1
        name.delete(0,'end');name.insert(0,new);name.focus_set();name.selection_range(0,'end')
    def named():
        p=capture()
        if p['name'] in (b['name'] for b in BASES.values()) and p not in BASES.values():
            duplicate();p=capture()
        return p
    def commit(apply):
        p=named()
        if p not in BASES.values():
            try:store_profile(p)
            except FileExistsError:
                if not messagebox.askyesno('Мои профили','Обновить «'+p['name']+'»? Для отдельной копии измените название.',parent=win):return
                store_profile(p,True)
        elif not apply:
            duplicate();notice.set('Укажите название копии и нажмите «Сохранить в „Мои профили“».');return
        if apply:save(p);win.destroy()
        else:
            reload_list();fill(p);notice.set('Сохранено в «Мои профили». Активный профиль пока не изменён.')
    def export():
        p=named()
        f=filedialog.asksaveasfilename(parent=win,defaultextension='.json',filetypes=[('JSON','*.json')])
        if not f:return
        if Path(f).suffix.lower()!='.json':raise ValueError('Укажите файл JSON.')
        if Path(f).exists():raise ValueError('Выберите новое имя файла.')
        write_json(Path(f),p)
    def preview(text):
        base=capture()
        options=extract(text)
        dlg=tk.Toplevel(win);dlg.title('Проверка импорта');dlg.transient(win)
        body=ttk.Frame(dlg,padding=12);body.pack(fill='both',expand=True)
        ttk.Label(body,text='Основа — '+base['name'],font=('Segoe UI',11,'bold'),wraplength=620).pack(anchor='w')
        ttk.Label(body,text='Выберите значения для переноса. При конфликте исходное значение сохраняется до выбора.').pack(anchor='w')
        grid=ttk.Frame(body);grid.pack(fill='x',pady=6)
        choices={}
        for col,t in enumerate(('Параметр','Сейчас','Перенести из документа')):
            ttk.Label(grid,text=t,foreground='#155960').grid(row=0,column=col,sticky='w',padx=5)
        evidence=tk.StringVar(dlg)
        def explain(k):
            n=choices[k].current()
            if n>0:evidence.set('Фрагмент • '+list(options[k].values())[n-1])
            else:evidence.set('В документе • '+' / '.join(list(options[k].values())[:2]))
        for row,(k,values) in enumerate(options.items(),1):
            old=(mode(base),base[k]) if k=='line' else base[k]
            conflict=len(values)>1
            label='Гарнитура' if k=='font' else LABELS[k]
            ttk.Label(grid,text=label+(' ⚠' if conflict else '')).grid(row=row,column=0,sticky='w',padx=5)
            ttk.Label(grid,text=display(k,old)[:28]).grid(row=row,column=1,sticky='w',padx=5)
            cbo=ttk.Combobox(grid,state='readonly',width=32,values=['Оставить как есть']+[display(k,v) for v in values])
            cbo.grid(row=row,column=2,padx=4,pady=3)
            cbo.current(0 if conflict else 1);choices[k]=cbo
            cbo.bind('<<ComboboxSelected>>',lambda e,key=k:explain(key))
            cbo.bind('<FocusIn>',lambda e,key=k:explain(key))
        explain(next(iter(options)))
        ttk.Label(body,textvariable=evidence,wraplength=595).pack(anchor='w')
        def accept():
            selected={k:list(options[k])[c.current()-1] for k,c in choices.items() if c.current()>0}
            try:new=merge(base,selected)
            except ValueError as exc:messagebox.showerror('Импорт',str(exc),parent=dlg);return
            for k,v in selected.items():
                if k=='line':spacing.set(MODES[v[0]]);v=v[1]
                if k=='justify':align.set(v);continue
                entries[k].delete(0,'end');entries[k].insert(0,str(v))
            if new!=base and base['name'] in (p['name'] for p in BASES.values()):duplicate()
            tabs.select(fmt);notice.set('Параметров перенесено — '+str(len(selected))+'. Проверьте значения и сохраните профиль.')
            dlg.destroy()
        button(body,'Перенести в редактор',accept);button(body,'Отмена',dlg.destroy)
        dlg.grab_set();win.wait_window(dlg)
        if parent:win.grab_set()
    def load():
        f=filedialog.askopenfilename(parent=win,filetypes=[('Требования','*.json *.docx *.txt *.pdf')])
        if not f:return
        path=Path(f)
        if path.suffix.lower()=='.json':
            p=read_profile(path)
            if confirm():
                fill(p);notice.set('Загружен полный профиль JSON. Проверьте поля и нажмите «Сохранить и применить».')
        else:preview(document_text(path))
    def paste():
        dlg=tk.Toplevel(win);dlg.transient(win);dlg.title('Вставьте фрагмент требований')
        text=ScrolledText(dlg,height=13,width=70,wrap='word',font=('Segoe UI',10))
        text.pack(fill='both',expand=True,padx=10,pady=10);text.focus_set()
        def accept():
            raw=text.get('1.0','end')
            try:extract(raw)
            except ValueError as e:messagebox.showerror('Текст',str(e),parent=dlg);return
            dlg.destroy();safe(lambda:preview(raw))()
        button(dlg,'Распознать',accept);button(dlg,'Закрыть',dlg.destroy)
        dlg.grab_set();win.wait_window(dlg)
        if parent:win.grab_set()
    selector.bind('<<ComboboxSelected>>',switch)
    win.protocol('WM_DELETE_WINDOW',close)
    reload_list()
    try:fill(active())
    except Exception as e:fill(BY);error(e)
    if parent:win.transient(parent);win.grab_set();win.wait_window()
    else:win.mainloop()

if __name__=='__main__':editor()
