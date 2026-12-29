"""Read-only local CSL fields, Mendeley Cite tags and RIS exports."""
import base64
import json
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from dataclasses import dataclass, field
from collections import defaultdict

W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

def norm(s):
    return ''.join(c for c in str(s).casefold().replace('ё','е') if c.isalnum())

def doi(s):
    return re.sub(r'^(?:doi:\s*|https?://(?:dx\.)?doi\.org/)','',str(s or '').strip().lower()).rstrip('.,;')

@dataclass
class Source:
    title:str=''
    author:str=''
    year:str=''
    doi:str=''
    uid:str=''
    places:list=field(default_factory=list)
    status:str=''

@dataclass
class Catalog:
    sources:list=field(default_factory=list)
    issues:list=field(default_factory=list)
    bib:dict=field(default_factory=dict)
    locations:set=field(default_factory=set)
    fields:int=0
    marked:bool=False

def item_source(item):
    d=item.get('itemData') or {}
    dates=d.get('issued') or {}
    parts=dates.get('date-parts') if isinstance(dates,dict) else None
    year=str(parts[0][0]) if parts and parts[0] else ''
    authors=', '.join(str(a.get('family') or a.get('literal') or a.get('given') or '') for a in d.get('author') or [] if isinstance(a,dict))
    return Source(str(d.get('title') or '').strip(),authors,year,doi(d.get('DOI') or d.get('doi')),str(item.get('id') or d.get('id') or ''))

def read_docx(path):
    with zipfile.ZipFile(path) as z:
        body=ET.fromstring(z.read('word/document.xml')).find(W+'body')
    cat=Catalog()
    nums={p:i for i,p in enumerate(body.iter(W+'p'),1)}
    texts={i:''.join(x.text or '' for x in p.iter(W+'t')).strip() for p,i in nums.items()}
    seen={}
    def accept(raw,i,encoded=False):
        cat.fields+=1
        cat.locations.add(i)
        try:
            if encoded:
                raw=base64.b64decode(raw+'='*(-len(raw)%4),altchars=b'-_',validate=True).decode('utf-8-sig')
            data=json.JSONDecoder().raw_decode(raw[raw.index('{'):])[0]
            items=data['citationItems']
            if not isinstance(items,list) or not items:raise ValueError()
        except (ValueError,TypeError,KeyError,RecursionError):
            cat.issues.append((i,'Не удалось прочитать данные ссылки. Обновите поле в Mendeley.'))
            return
        for item in items:
            try:src=item_source(item)
            except (TypeError,AttributeError,IndexError,KeyError):
                cat.issues.append((i,'Повреждена запись внутри групповой ссылки.'));continue
            if not src.title and not src.doi:
                cat.issues.append((i,'В ссылке нет названия и DOI. Проверьте карточку источника.'))
            key=('doi',src.doi) if src.doi else ('id',src.uid) if src.uid else ('text',norm(src.title),src.year,norm(src.author))
            if key not in seen:
                seen[key]=src
                cat.sources.append(src)
            old=seen[key]
            if old.title and src.title and norm(src.title)!=norm(old.title):
                cat.issues.append((i,'Один идентификатор у разных названий. Сверьте с абзацем '+str(old.places[0])))
            if not old.title:old.title=src.title
            if i not in old.places:old.places.append(i)
    def mark(indices):
        cat.marked=True
        for i in indices:
            if texts.get(i):cat.bib[i]=texts[i]
    def code(raw,i):
        if not re.search(r'\bADDIN\b',raw,re.I) or 'ZOTERO' in raw.upper():return False
        if 'CSL_BIBLIOGRAPHY' in raw.upper():return True
        if 'CSL_CITATION' in raw.upper():accept(raw,i)
        return False
    stack=[]
    i=0
    for node in body.iter():
        if node.tag==W+'p':i=nums[node]
        elif node.tag==W+'sdt':
            tag=node.find(W+'sdtPr/'+W+'tag')
            if tag is None:continue
            value=tag.get(W+'val','')
            inner=[nums[p] for p in node.iter(W+'p')]
            loc=inner[0] if inner else i
            if value.startswith('MENDELEY_CITATION_v3_'):
                accept(value[len('MENDELEY_CITATION_v3_'):],loc,True)
            elif value.startswith('MENDELEY_BIBLIOGRAPHY'):mark(inner or [loc])
            elif value.startswith('MENDELEY_CITATION'):
                cat.issues.append((loc,'Версия метки Mendeley не поддерживается. Проверьте вручную.'))
        elif node.tag==W+'fldSimple':
            if code(node.get(W+'instr',''),i):mark([i])
        elif node.tag==W+'fldChar':
            kind=node.get(W+'fldCharType')
            if kind=='begin':stack.append([i,[],False])
            elif stack and kind=='separate':stack[-1][2]=True
            elif stack and kind=='end':
                first,pieces,_=stack.pop()
                if code(''.join(pieces),first):mark(range(first,i+1))
        elif node.tag==W+'instrText' and stack and not stack[-1][2]:
            stack[-1][1].append(node.text or '')
    for first,pieces,_ in stack:
        if 'CSL_' in ''.join(pieces):cat.issues.append((first,'Незакрытое поле CSL. Обновите ссылки в Word.'))
    if not cat.marked:
        inside=False
        for j,t in texts.items():
            if norm(t) in ('списоклитературы','списокиспользованныхисточников','библиографическийсписок','references','bibliography'):
                inside=True
            elif re.match(r'^(приложение|список публикаций соискателя)\b',t,re.I):inside=False
            elif inside and t:cat.bib[j]=t
    match_sources(cat)
    return cat

def match_sources(cat):
    text='\n'.join(cat.bib.values())
    normalized=norm(text)
    dois={doi(m) for m in re.findall(r'10\.\d{4,9}/[^\s<>]+',text,re.I)}
    for src in cat.sources:
        title=norm(src.title)
        if src.doi and src.doi in dois:src.status='Найден DOI'
        elif len(title)>=10 and title in normalized:src.status='Найдено название'
        elif not text:src.status='Список не распознан'
        elif src.doi or len(title)>=10:
            src.status='Проверить список'
            if src.places:cat.issues.append((src.places[0],'Не найдено точное совпадение в списке. Проверьте '+(src.title or src.doi)[:130]))
        else:src.status='Недостаточно данных'
    if cat.fields and not text:cat.issues.append((0,'Список литературы не распознан. Сверка Mendeley не выполнена.'))

def read_ris(path):
    raw=Path(path).read_bytes()
    try:text=raw.decode('utf-8-sig')
    except UnicodeDecodeError:text=raw.decode('cp1251')
    result=[]
    record=defaultdict(list)
    for line in text.splitlines()+['ER  -']:
        m=re.match(r'^([A-Z0-9]{2})\s+-\s*(.*)',line)
        if not m:continue
        tag,val=m.groups()
        if tag in ('TY','ER') and record:
            get=lambda *tags:next((record[k][0] for k in tags if record.get(k)),'')
            result.append(Source(get('TI','T1','CT'),', '.join(record.get('AU') or record.get('A1',[])),get('PY','Y1','DA')[:4],doi(get('DO'))))
            record.clear()
        if tag!='ER':record[tag].append(val.strip())
    if not result:raise ValueError('Не найдено записей RIS.')
    return result

def compare_ris(cat,path):
    library=Catalog(read_ris(path),bib=cat.bib)
    match_sources(library)
    return library.sources

def show(path=None,parent=None):
    import tkinter as tk
    from tkinter import ttk,filedialog,messagebox
    win=tk.Toplevel(parent) if parent else tk.Tk()
    win.title('Литература • Mendeley')
    win.geometry('1050x560')
    bar=ttk.Frame(win,padding=8);bar.pack(fill='x')
    info=tk.StringVar(win,value='Выберите локальный DOCX или экспорт RIS.')
    ttk.Label(win,textvariable=info,wraplength=900).pack(anchor='w',padx=10)
    detail=tk.StringVar(win)
    ttk.Label(win,textvariable=detail,wraplength=900).pack(side='bottom',anchor='w',padx=10,pady=8)
    tree=ttk.Treeview(win,columns=('title','author','year','doi','where','status'),show='headings')
    for key,label,width in zip(tree['columns'],['Название','Авторы','Год','DOI','Абзацы','Сверка со списком'],[310,150,55,160,95,160]):
        tree.heading(key,text=label);tree.column(key,width=width)
    for axis,side,fill in [('x','bottom','x'),('y','right','y')]:
        sb=ttk.Scrollbar(win,orient='horizontal' if axis=='x' else 'vertical',command=getattr(tree,axis+'view'))
        sb.pack(side=side,fill=fill);tree.configure(**{axis+'scrollcommand':sb.set})
    tree.pack(fill='both',expand=True,padx=8)
    cat=Catalog();docname='';data=[];query=tk.StringVar(win)
    def refresh(*args):
        tree.delete(*tree.get_children());detail.set('')
        for s in data:
            row=(s.title,s.author,s.year,s.doi,', '.join(map(str,s.places)),s.status)
            if norm(query.get()) in norm(' '.join(row)):tree.insert('','end',values=row)
    def selected(event):
        if tree.selection():detail.set('  •  '.join(tree.item(tree.selection()[0],'values')))
    tree.bind('<<TreeviewSelect>>',selected)
    def open_file(p=None,ris=False):
        nonlocal cat,data,docname
        p=p or filedialog.askopenfilename(parent=win,filetypes=[('RIS','*.ris')] if ris else [('Word','*.docx')])
        if not p:return
        try:
            if ris:
                data=compare_ris(cat,p)
                info.set(f'RIS — {len(data)} записей. Список для сверки — {docname or "не выбран"}. Не все работы библиотеки обязаны цитироваться.')
            else:
                cat=read_docx(p);docname=Path(p).name
                data=cat.sources or [Source(title=t,places=[i],status='Текст списка') for i,t in cat.bib.items()]
                info.set(f'{docname} • Полей CSL — {cat.fields}, источников — {len(cat.sources)}, абзацев списка — {len(cat.bib)}, замечаний — {len(cat.issues)}. '+('Показан текст списка, если найден.' if not cat.sources else ''))
            query.set('')
        except Exception as e:messagebox.showerror('Литература',str(e),parent=win)
    ttk.Button(bar,text='Открыть DOCX',command=open_file).pack(side='left')
    ttk.Button(bar,text='Сверить RIS…',command=lambda:open_file(ris=True)).pack(side='left',padx=6)
    ttk.Label(bar,text='Поиск').pack(side='left');ttk.Entry(bar,textvariable=query,width=36).pack(side='left')
    query.trace_add('write',refresh)
    if path:open_file(path)
    if not parent:win.mainloop()

if __name__=='__main__':
    import sys
    show(base64.b64decode(sys.stdin.readline().strip()).decode('utf-8') if '--stdin' in sys.argv else None)
