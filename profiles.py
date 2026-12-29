import json, os, re, tempfile, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

BASE=Path(__file__).resolve().parent
ACTIVE=BASE/'active_profile.json'
BY=dict(country='BY',name='Беларусь • ВАК 22.08.2022',font='Times New Roman',size_min=14,size=14,line=18,indent=1.25,left=3,right=1.5,top=2,bottom=2,justify=True,
        headings=['Содержание','Введение','Общая характеристика работы','Заключение','Список использованных источников','Библиографический список','Список публикаций соискателя ученой степени','Основные научные результаты диссертации','Рекомендации по практическому использованию результатов'])
RU=dict(country='RU',name='Россия • ГОСТ Р 7.0.11-2011',font='',size_min=12,size=14,line=1.5,indent=None,left=2.5,right=1,top=2,bottom=2,justify=False,headings=['Оглавление','Введение','Заключение','Список литературы'])
LABELS=dict(name='Название',font='Гарнитура (можно оставить пустой)',size_min='Минимум, пт',size='Максимум, пт',line='Интервал',indent='Отступ, см',left='Слева, см',right='Справа, см',top='Сверху, см',bottom='Снизу, см',headings='Заголовки через точку с запятой')
def validate(p):
    if not isinstance(p,dict) or set(p)!=set(RU) or p['country'] not in ('RU','BY'):
        raise ValueError('Неверная схема профиля. Используйте шаблон RU_GOST.json.')
    for k in ('font','name'):
        if not isinstance(p[k],str) or len(p[k])>100 or (p[k] and not p[k].isprintable()):raise ValueError(LABELS[k])
    if not p['name'].strip() or type(p['justify'])!=bool:raise ValueError('Проверьте название и выравнивание.')
    if not isinstance(p['headings'],list) or not 1<=len(p['headings'])<=40 or not all(isinstance(t,str) and t.strip() and len(t)<=180 and t.isprintable() for t in p['headings']):raise ValueError('Проверьте заголовки.')
    for k in ('size_min','size','left','right','top','bottom','line','indent'):
        x=p[k]
        if x is None and k=='indent' and p['country']=='RU':continue
        lo,hi=(1,100) if k.startswith('size') else ((0.5,5 if p['country']=='RU' else 100) if k=='line' else (0,10))
        if type(x) not in (int,float) or not lo<=x<=hi:raise ValueError(f'{LABELS[k]} — допустимо от {lo} до {hi}')
    if p['size_min']>p['size']:raise ValueError('Минимальный кегль превышает максимальный.')
    return p

def read_profile(path):
    if path.stat().st_size>65536:raise ValueError('Профиль больше 64 КБ')
    return validate(json.loads(path.read_text(encoding='utf-8-sig')))
def active():
    return read_profile(ACTIVE) if ACTIVE.exists() else BY.copy()
def save(p):
    text=json.dumps(validate(p),ensure_ascii=False,indent=2)
    with tempfile.NamedTemporaryFile(mode='w',encoding='utf8',dir=BASE,delete=False) as f:f.write(text)
    os.replace(f.name,ACTIVE)
def config(p,disabled):
    cfg=dict(validate(p),disabled=list(disabled))
    if p['country']=='RU':
        for cat in ['Объём (ручная проверка)','Публикации автора','Главы и выводы']:
            if cat not in cfg['disabled']:cfg['disabled'].append(cat)
    return cfg

def parse_text(path):
    if path.suffix.lower()=='.docx':
        w='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        with zipfile.ZipFile(path) as z:
            if z.getinfo('word/document.xml').file_size>8000000:raise ValueError('Слишком большой документ требований.')
            root=ET.fromstring(z.read('word/document.xml'))
        text='\n'.join(''.join(t.text or '' for t in p.iter(w+'t')) for p in root.iter(w+'p'))
    elif path.suffix.lower()=='.txt' and path.stat().st_size<=2000000:
        try:text=path.read_text(encoding='utf-8-sig')
        except UnicodeDecodeError:text=path.read_text(encoding='cp1251')
    else:raise ValueError('Поддерживаются JSON, DOCX и TXT до 2 МБ текста.')
    found={};conflicts=set()
    def add(k,v):
        if k in found and found[k]!=v:conflicts.add(k)
        found[k]=v
    def number(x):return float(x.replace(',','.'))
    for t in text.lower().replace('ё','е').splitlines():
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
            x=m[1];add('line',number(x) if x[0].isdigit() else (1.5 if x.startswith('пол') else 1 if x.startswith('од') else 2))
        if re.search(r'через полтора интервала',t):add('line',1.5)
    for k in conflicts:found.pop(k,None)
    if not found:raise ValueError('Однозначные параметры не найдены. Задайте их вручную в профиле России.')
    return found,conflicts

def editor(parent=None):
    win=tk.Toplevel(parent) if parent else tk.Tk()
    win.title('Dissertation Auditor • Требования')
    box=ttk.Frame(win,padding=14);box.pack(fill='both',expand=True)
    country=tk.StringVar(win);fields={};align=tk.BooleanVar(win)
    bar=ttk.Frame(box);bar.pack(fill='x')
    grid=ttk.Frame(box);grid.pack(fill='x',pady=8)
    for j,k in enumerate(LABELS):
        row,col=divmod(j,2)
        if k=='headings':row+=1;col=0
        ttk.Label(grid,text=LABELS[k]).grid(row=row*2,column=col,sticky='w',padx=4)
        e=ttk.Entry(grid,width=35);e.grid(row=row*2+1,column=col,columnspan=2 if k=='headings' else 1,sticky='ew',padx=4,pady=2);fields[k]=e
    ttk.Checkbutton(box,text='Проверять выравнивание по ширине',variable=align).pack(anchor='w')
    note=tk.StringVar(win)
    ttk.Label(box,textvariable=note,wraplength=520,foreground='#155960').pack(anchor='w',pady=8)
    def fill(p):
        country.set(p['country']);align.set(p['justify'])
        for k,e in fields.items():
            x=p[k];e.delete(0,'end');e.insert(0,'; '.join(x) if k=='headings' else '' if x is None else str(x))
        note.set('Россия • Интервал задаётся множителем. Пустой отступ означает 5 знаков. Пустая гарнитура отключает её проверку.' if country.get()=='RU' else 'Беларусь • Интервал задаётся в пунктах. Одинарный интервал тоже допускается.')
    def capture():
        p=dict(country=country.get(),justify=align.get())
        for k,e in fields.items():
            x=e.get().strip()
            if k=='headings':p[k]=[t.strip() for t in x.split(';') if t.strip()]
            elif k in ('name','font'):p[k]=x
            elif k=='indent' and not x:p[k]=None
            else:p[k]=float(x.replace(',','.'))
        if p!=RU and p!=BY and p['name'] in (BY['name'],RU['name']):
            p['name']='Свой профиль • '+p['country']
        return validate(p)
    def load():
        f=filedialog.askopenfilename(parent=win,filetypes=[('Требования','*.json *.docx *.txt')])
        if not f:return
        path=Path(f)
        try:
            if path.suffix.lower()=='.json':fill(read_profile(path));return
            changes,bad=parse_text(path)
            msg='Черновик поверх российского ГОСТ. Найдены параметры:\n'+'\n'.join(f'{LABELS[k]} — {v}' for k,v in changes.items())
            if bad:msg+='\nПротиворечия, оставлены значения ГОСТ: '+', '.join(LABELS[k] for k in sorted(bad))
            if messagebox.askokcancel('Сверьте с документом',msg+'\nОстальные значения взяты из ГОСТ. Перенести в редактор?',parent=win):
                fill(dict(RU,**changes,name='Россия • '+path.stem[:70]))
        except Exception as e:messagebox.showerror('Импорт',str(e),parent=win)
    def finish(export=False):
        try:
            data=capture()
            if export:
                f=filedialog.asksaveasfilename(parent=win,defaultextension='.json',filetypes=[('Профиль','*.json')])
                if f:
                    if Path(f).suffix.lower()!='.json':raise ValueError('Нужно расширение .json')
                    with open(f,'x',encoding='utf-8') as out:json.dump(data,out,ensure_ascii=False,indent=2)
                return
            save(data);win.destroy()
        except Exception as e:messagebox.showerror('Требования',str(e),parent=win)
    for label,cb in [('Россия • ГОСТ',lambda:fill(RU)),('Беларусь • ВАК',lambda:fill(BY)),('Загрузить файл…',load)]:
        ttk.Button(bar,text=label,command=cb).pack(side='left',padx=3)
    foot=ttk.Frame(box);foot.pack(fill='x')
    for label,cb in [('Применить для новых проверок',finish),('Экспорт JSON',lambda:finish(True)),('Отмена',win.destroy)]:
        ttk.Button(foot,text=label,command=cb).pack(side='left',padx=3)
    try:fill(active())
    except Exception as e:fill(BY);messagebox.showerror('Выберите профиль заново',str(e),parent=win)
    if parent:win.transient(parent);win.grab_set();win.wait_window()
    else:win.mainloop()
if __name__=='__main__':editor()
