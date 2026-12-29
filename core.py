from structure import inspect_layout, CATEGORIES, text_of, clean
from mendeley import read_docx
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import json, zipfile, xml.etree.ElementTree as ET, re, collections, html, pathlib
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

def val(e,k='val'):
    return e.get(W+k) if e is not None else None

RULES = {
 'Размер шрифта': ('Размер шрифта:',), 'Гарнитура': ('Шрифт:',),
 'Цвет текста': ('Цвет текста',), 'Интервал': ('Интервал',),
 'Абзацный отступ': ('Отступ первой',), 'Выравнивание': ('Нет выравнивания',),
 'Поля': ('Поле ',), 'Формат страницы': ('Формат отличается',),
 'Повтор абзацев': ('Повтор текста',), 'Повтор слов': ('Повтор соседних',),
 'Двойные пробелы': ('Двойные пробелы',), 'Номера подписей': ('Повтор номера',),
 'Ссылки на рисунки и таблицы': ('Не найдена явная ссылка',),
 'Библиография': ('Ссылка [','Не найдена числовая','Нумерованный список'),
 'Структура': ('Не распознан заголовок',), 'Объём (ручная проверка)': ('Пункты 10, 21',)
}
from profiles import BASE as PROFILE_DIR
SETTINGS=PROFILE_DIR/'settings.json'
def category(msg):
    return next((k for k,v in RULES.items() if msg.startswith(v)), None)

# Keep the entire number, including the appendix letter, in both passes.
CAP_NUMBER=r'(?:[а-яёa-z]\s*\.\s*)?\d+(?:\.\d+)*(?!\w|\.\d)'
CAPTION=re.compile(r'^(рисунок|рис\.|таблица|табл\.)\s*('+CAP_NUMBER+r')\s*(?:[-–—.:]|$)',re.I)
CONTINUATION=re.compile(r'^(?:продолжение|окончание)\s+табл(?:ицы|\.)\s*'+CAP_NUMBER+r'\s*(?:[-–—.:]|$)',re.I)
CAP_REF=re.compile(r'\b(рис(?:унк\w*|унок|\.)|табл(?:иц\w*|\.))\s*('+CAP_NUMBER+r')',re.I)

def caption_number(value):
    return ''.join(value.split()).upper()

def audit(path, cfg, skip=None):
    by_profile=cfg.get('country','BY')=='BY'
    line_mode=cfg.get('line_mode','either' if by_profile else 'multiple')
    manual_indent=False
    issues=[]; counts=collections.Counter(); paras=[]; captions=collections.defaultdict(list); refs=set(); bib=set(); in_bib=False
    previews={}
    def add(level,loc,msg):
        if category(msg) not in cfg.get("disabled", []):
            issues.append((level,loc,msg,previews.get(loc, "")))
    with zipfile.ZipFile(path) as z:
        root=ET.fromstring(z.read('word/document.xml'))
        styles=ET.fromstring(z.read('word/styles.xml')) if 'word/styles.xml' in z.namelist() else ET.Element('styles')
        sm={val(s,'styleId'):s for s in styles.findall(W+'style')}
        defaults=styles.find(W+'docDefaults')
        def props(p,kind):
            chain=[]; pp=p.find(W+'pPr'); sid=val(pp.find(W+'pStyle')) if pp is not None else None
            if not sid: sid=next((k for k,s in sm.items() if val(s,'default')=='1' and val(s,'type')=='paragraph'),None)
            seen=set()
            while sid in sm and sid not in seen:
                seen.add(sid); s=sm[sid]; chain.append(s.find(W+kind)); sid=val(s.find(W+'basedOn'))
            d=defaults.find(W+kind+'Default/'+W+kind) if defaults is not None else None
            return [x for x in [p.find(W+kind),*chain,d] if x is not None]
        def attr(chain,tag,key='val'):
            for x in chain:
                v=val(x.find(W+tag),key)
                if v is not None:return v
        body=root.find(W+'body'); seen_text={}; headings=[]
        cells={p for table in body.iter(W+'tbl') for p in table.iter(W+'p')}
        all_paras=list(body.iter(W+'p'))
        def emit(group,i,message):
            if group not in cfg.get('disabled',[]):
                issues.append((group,f'Абзац {i}',message,text_of(all_paras[i-1])[:160]))
        special,excluded=inspect_layout(body,cfg,sm,props,attr,cells,emit)
        if skip is not None:skip.update(excluded)
        for i,p in enumerate(all_paras,1):
            t=''.join(x.text or '' for x in p.iter(W+'t')).strip(); loc=f'Абзац {i}'
            if not t:continue
            preview=re.sub(r"\s+", " ", t).strip()
            previews[loc]=preview[:160]+("…" if len(preview)>160 else "")
            counts['Абзацы']+=1; counts['Слова']+=len(t.split())
            if i in excluded:continue
            paras.append(text_of(p))
            if clean(text_of(p)) in ('список литературы','список источников','список использованных источников','библиографический список'):in_bib=True
            if re.fullmatch(r'приложение(?:\s+[а-яa-z0-9])?',clean(t)):in_bib=False
            if i in special:continue
            low=t.lower(); pp=p.find(W+'pPr'); sid=val(pp.find(W+'pStyle')) if pp is not None else None
            sn=val(sm[sid].find(W+'name')) if sid in sm else ''
            heading=bool(re.search(r'heading|заголовок',sn or '',re.I)) or bool(re.match(r'^(введение|заключение|список (литературы|источников|использованных источников)|оглавление|содержание|глава\s+\d+)',low))
            if heading:headings.append(low)
            if low.strip() in [x.lower() for x in cfg.get("headings",[])]:heading=True
            if re.fullmatch(r'список (литературы|источников|использованных источников)',low):in_bib=True
            if re.fullmatch(r'приложение(?:\s+[а-яa-z0-9])?',low):in_bib=False
            label=text_of(p)
            is_caption=CAPTION.match(label) or CONTINUATION.match(label)
            if len(t)>100:
                norm=re.sub(r'\s+',' ',low)
                if norm in seen_text:add('Замечание',loc,'Повтор текста: '+seen_text[norm])
                else:seen_text[norm]=loc
            if re.search(r'\b(\w{3,})\s+\1\b',low):add('Замечание',loc,'Повтор соседних слов')
            if '  ' in t:add('Замечание',loc,'Двойные пробелы')
            if p not in cells and not heading and not in_bib and not is_caption and len(t)>80:
                pc=props(p,'pPr'); rc=props(p,'rPr'); sizes=set(); fonts=set()
                for r in p.findall(W+'r'):
                    if not ''.join(x.text or '' for x in r.iter(W+'t')).strip():continue
                    rp=r.find(W+'rPr'); chain=([rp] if rp is not None else [])+rc
                    size=attr(chain,'sz'); font=attr(chain,'rFonts','ascii') or attr(chain,'rFonts','hAnsi')
                    if size and size.isdigit():sizes.add(int(size)/2)
                    if font:fonts.add(font)
                lo=cfg.get('size_min',cfg['size']);hi=cfg['size']
                if any(not lo<=x<=hi for x in sizes):
                    expected=f'{lo:g}–{hi:g}' if lo!=hi else f'{hi:g}'
                    add('Проверить',loc,f'Размер шрифта: {sorted(sizes)}, ожидается {expected} пт')
                if cfg['font'] and any(x.casefold()!=cfg['font'].casefold() for x in fonts):add('Проверить',loc,'Шрифт: '+', '.join(sorted(fonts))+' → '+cfg['font'])
                line=attr(pc,'spacing','line'); rule=attr(pc,'spacing','lineRule')
                if line_mode=='multiple':
                    if line is None:add('Ограничение',loc,'Интервал не определён в DOCX, проверьте вручную')
                    elif rule not in (None,'auto') or abs(int(line)/240-cfg['line'])>0.01:
                        add('Проверить',loc,f'Интервал — ожидается множитель {cfg["line"]:g}')
                elif line_mode=='exact' and (rule!='exact' or not line or not line.isdigit()):
                    add('Проверить',loc,f'Интервал — ожидается точно {cfg["line"]:g} пт')
                elif rule=='exact' and line and line.isdigit():
                    if abs(int(line)/20-cfg['line'])>0.1:add('Проверить',loc,f'Интервал {int(line)/20:g} пт, ожидается {cfg["line"]:g} пт')
                elif rule not in (None,'auto') or line not in (None,'240'):add('Проверить',loc,f'Интервал — ожидается одинарный или фиксированный {cfg["line"]:g} пт')
                indent=attr(pc,'ind','firstLine')
                chars=attr(pc,'ind','firstLineChars')
                if cfg['indent'] is None:
                    if chars is None:manual_indent=True
                    elif int(chars)!=500:add('Проверить',loc,'Отступ первой строки должен составлять 5 знаков')
                elif abs(int(indent or 0)*2.54/1440-cfg['indent'])>0.06:add('Проверить',loc,f'Отступ первой строки — ожидается {cfg["indent"]:g} см')
                if cfg.get('justify',True) and attr(pc,'jc') not in ('both','distribute'):add('Проверить',loc,'Нет выравнивания по ширине')
                for r in p.findall(W+'r'):
                    rp=r.find(W+'rPr'); color=attr(([rp] if rp is not None else [])+rc,'color')
                    if color and color.lower() not in ('auto','000000'):add('Проверить',loc,'Цвет текста отличается от черного');break
        for j,s in enumerate(root.iter(W+'sectPr'),1):
            mar=s.find(W+'pgMar')
            for k,label in [('left','левое'),('right','правое'),('top','верхнее'),('bottom','нижнее')]:
                v=val(mar,k)
                if v and abs(int(v)*2.54/1440-cfg[k])>0.06:add('Проверить',f'Раздел {j}',f'Поле {label}: {int(v)*2.54/1440:.2f} см; ожидается {cfg[k]}')
            sz=s.find(W+'pgSz'); w=val(sz,'w'); h=val(sz,'h')
            if w and h and not any(abs(int(w)-x)<30 and abs(int(h)-y)<30 for x,y in ([(11906,16838),(16838,11906)]+([] if not by_profile else [(16838,23811),(23811,16838)]))):add('Проверить',f'Раздел {j}','Формат отличается от А4' if not by_profile else 'Формат отличается от А4/А3 (п. 20)')
        counts['Таблицы']=len(list(root.iter(W+'tbl'))); counts['Рисунки (объекты)']=len(list(root.iter(W+'drawing')))
        if manual_indent:add('Ограничение','Документ','Отступ первой строки — вручную сверьте 5 знаков и единообразие. В DOCX не везде задано число знаков.')
        for term in cfg.get('headings') or ['содержание','введение','общая характеристика работы','заключение','список использованных источников','библиографический список','список публикаций соискателя ученой степени','основные научные результаты диссертации','рекомендации по практическому использованию результатов']:
            if not any(clean(term)==clean(t) for t in paras):add('Проверить','Структура','Не распознан заголовок: '+term.lower())
    if by_profile:add('Ограничение','Объем','Пункты 10, 21: введение до 6 страниц, кандидатская обычно до 100 страниц без иллюстраций, таблиц, списка литературы и приложений. Требуется ручной подсчет в Word.')
    return counts,issues

CHECKS=['Цель и задачи согласованы с выводами','Научная новизна отделена от практической значимости','Описаны назначение прибора и условия эксплуатации','Обоснованы метрологические характеристики и погрешность','Описаны калибровка, воспроизводимость и неопределённость','Обоснованы выборка, статистика и критерии сравнения (если применимо)','Описаны риски, безопасность и применимые стандарты','Указаны этические разрешения и согласие (если применимо)','Сравнение с аналогами подтверждено источниками','Ограничения исследования и область применимости сформулированы']

from pathlib import Path
from collections import defaultdict
from decimal import Decimal
M='{http://schemas.openxmlformats.org/officeDocument/2006/math}'
EXTRA=CATEGORIES+['Mendeley','Формулы','Публикации автора','Сокращения','Единицы','Сверка чисел','Обозначения','Автореферат','Главы и выводы']
COLS=['Задача','Новизна / н. п.','Доказательство','Вывод','Публикация / н. п.']
CHECKS += [
 'Тема, цель, объект и предмет согласованы с паспортом специальности',
 'Нерешённая проблема показана на примере ближайшего аналога',
 'Для каждого положения на защиту есть данные и указана граница применимости',
 'Личный вклад отделён от результатов соавторов',
 'Приведены условия эксперимента и исходные данные для повторения расчётов',
 'Уточнено, какие результаты получены на стенде, в модели и в клинике',
 'Сверены числа, размерности, формулы и подписи в финальном Word',
 'Проверены заимствования, кавычки и первоисточники',
 'Выводы по главам сопоставлены с собственными публикациями',
 'Проверены сведения о внедрении и подтверждающие документы',
 'Проверены титульный лист, подписи, оглавление, пагинация и объём',
 'Автореферат сверён по цели, новизне, положениям, выводам и числам',
 'Действующие требования ВАК, совета и комплект документов уточнены',
 'Доклад отрепетирован, вопросы независимого рецензента разобраны',
 'Существенные замечания руководителя устранены']
def paragraphs(path):
    with zipfile.ZipFile(path) as z:
        body=ET.fromstring(z.read('word/document.xml')).find(W+'body')
    out={}
    for i,p in enumerate(body.iter(W+'p'),1):
        t=''.join((x.text or '') if x.tag in (W+'t',M+'t') else ' ' if x.tag in (W+'tab',W+'br') else '' for x in p.iter()).strip()
        if t:out[i]=(t, p.find('.//'+M+'oMath') is not None)
    if not out: raise ValueError('В DOCX нет читаемого текста.')
    return out

num=r'\d+(?:\.\d+)*'
units=r'мм рт\. ст\.|мм|мВ|мА|мс|кГц|МГц|Гц|см|кг|мкм|мл|В|А|Ом|Па|кПа|Вт|м|с|°C|°С|%|mm|Hz|mV|ms'
measure=re.compile(r'(?<![\w.,])([−+-]?\d+(?:[.,]\d+)?)([ \xa0]*)('+units+r')(?!\w)')
def values(t):
    for m in measure.finditer(t):
        yield (Decimal(m[1].replace(',','.').replace('−','-')),m[3].replace('°С','°C')),m

def citations(t):
    for block in re.findall(r'\[([^\[\]]+)\]',t):
        for part in re.split('[;,]',block):
            m=re.fullmatch(r'\s*(\d{1,5})(?:\s*[-–—]\s*(\d{1,5}))?\s*([-–—]\s*[АAаa])?\s*',part)
            if m:
                a,b=int(m[1]),int(m[2] or m[1])
                if 0<=b-a<=500:
                    for n in range(a,b+1): yield str(n)+('-А' if m[3] else '')

def analyze(path,cfg,abstract=None):
    skip=set()
    counts,old=audit(path,cfg,skip)
    rows=[(category(msg) or level,loc,msg,prev) for level,loc,msg,prev in old]
    doc=paragraphs(path)
    other=paragraphs(abstract) if abstract else {}
    def warn(cat,i,msg,src=doc):
        if cat in cfg['disabled']:return
        loc=('Абзац ' if src is doc else 'Автореферат ') + str(i) if i else 'Документ'
        rows.append((cat,loc,msg,src[i][0][:160] if i else ''))
    defs={};refs={};bib={};cited={};abbr={};symbols={};nums=set();metrics={};last={}
    catalog=read_docx(path) if 'Mendeley' not in cfg['disabled'] else None
    managed=bool(catalog and (catalog.marked or catalog.fields))
    if catalog and (managed or catalog.issues):
        counts['Поля CSL']=catalog.fields
        counts['Источники CSL']=len(catalog.sources)
        for i,message in catalog.issues:
            warn('Mendeley',i if i in doc else 0,message)
    chapters=[];mode=''
    for i,(t,math) in doc.items():
        if i in skip:continue
        low=' '.join(t.lower().replace('ё','е').split())
        if clean(low) in ['список использованных источников','библиографический список','список литературы','список источников']:mode='lit'
        if low in ('список публикаций соискателя ученой степени','список публикаций соискателя'):mode='author'
        if re.fullmatch(r'приложение(?:\s+[а-яa-z0-9])?',low):mode=''
        if mode:
            m=re.match(r'^\[?(\d{1,5})\s*([-–—]\s*[АAаa])?(?:\]|[.)]|\s)\s*',t)
            if m:
                k=m[1]+('-А' if m[2] or mode=='author' else '')
                if k in bib:warn('Публикации автора' if '-' in k else 'Библиография',i,'Повтор записи '+k)
                bib[k]=i
            continue
        for k in citations(t):cited.setdefault(k,i)
        ch=re.match(r'^глава\s+(\d+)\b',low)
        if ch and not re.search(r'\.{3,}|\t',t):
            if chapters and int(ch[1])!=chapters[-1][0]+1:warn('Главы и выводы',i,'Проверьте последовательность глав')
            chapters.append([int(ch[1]),i,False,False])
        if chapters and re.match(r'^выводы\b|^краткие выводы',low):chapters[-1][2]=True
        if chapters and chapters[-1][2] and any('-А' in k for k in citations(t)):chapters[-1][3]=True
        cap=CAPTION.match(t)
        continuation=CONTINUATION.match(t)
        eq=re.search(r'\(('+num+r')\)\s*[.,;]?\s*$',t) if not cap and (math or '=' in t) else None
        if cap or eq:
            kind,n=('Формула',eq[1]) if eq else ('Таблица' if cap[1].lower().startswith('табл') else 'Рисунок',caption_number(cap[2]))
            cat='Формулы' if eq else 'Номера подписей'
            group=(kind,n.rpartition('.')[0])
            if (kind,n) in defs:warn(cat,i,f'{kind} {n} повторяет номер из абзаца {defs[kind,n]}')
            elif group in last and int(n.split('.')[-1])!=last[group]+1:warn(cat,i,f'{kind} {n} — проверьте последовательность')
            defs[kind,n]=i;last[group]=int(n.split('.')[-1])
        if not cap and not continuation:
            for m in CAP_REF.finditer(t):
                refs.setdefault(('Рисунок' if m[1].lower().startswith('р') else 'Таблица',caption_number(m[2])),i)
        for n in re.findall(r'(?:формул\w*|выражени\w*|уравнени\w*)\s*\(('+num+r')\)',low):refs.setdefault(('Формула',n),i)
        for x in re.findall(r'\b[А-ЯЁA-Z]{2,9}\b',t):
            if not t.isupper() and x not in ('РБ','ГОСТ','ВАК','СИ','РФ','СССР'):abbr.setdefault(x,i)
        for x,d in re.findall(r'(?:^где\s+|^|[;,]\s*)([a-zA-Zα-ω])\s+[–—-]\s+([^;,.\n]+)',t):
            if x in symbols and symbols[x][0]!=d.lower():warn('Обозначения',i,f'{x} — другое определение в абзаце {symbols[x][1]}')
            symbols[x]=(d.lower(),i)
        for v,m in values(t):
            nums.add(v)
            if not m[2]:warn('Единицы',i,'Проверьте пробел перед единицей в «'+m[0]+'»')
            key=re.search(r'(погрешность|точность|чувствительность|частота|специфичность)\s*(?:составила|равна|=|:)?\s*$',t[:m.start()].lower())
            if key:
                k=(key[1],v[1])
                if k in metrics and metrics[k][0]!=v[0]:warn('Сверка чисел',i,f'{key[1]} — в абзаце {metrics[k][1]} указано {metrics[k][0]} {v[1]}. Сверьте условия.')
                metrics[k]=(v[0],i)
    for n,i,end,pub in chapters:
        if not end:warn('Главы и выводы',i,'Не распознан заголовок выводов по главе')
        elif not pub:warn('Публикации автора',i,'После заголовка выводов не найдена ссылка вида [1-А]')
    for key in sorted(defs.keys() ^ refs.keys()):
        kind,n=key
        cat='Формулы' if kind=='Формула' else 'Ссылки на рисунки и таблицы'
        warn(cat,defs.get(key) or refs.get(key),kind+' '+n+(' — нет явной ссылки' if key in defs else ' — не найден объект'))
    for suffix,cat in [('', 'Библиография'),('-А','Публикации автора')]:
        if not suffix and managed:
            # Do not infer the order of dynamic CSL entries from rendered text.
            if not catalog.sources:
                warn('Библиография',0,'Обнаружены поля библиографии без доступных карточек CSL. Сверьте список через «Литература».')
            elif any(not k.endswith('-А') and i not in catalog.locations for k,i in cited.items()):
                warn('Библиография',0,'Есть числовые ссылки вне полей CSL. Проверьте вручную, автоматическая сверка ограничена полями.')
            continue
        group={k for k in bib if k.endswith('-А')==bool(suffix)}
        if not group:warn(cat,0,'Записи с явными номерами не найдены. Проверьте автоматическую нумерацию вручную.')
        else:
            for k in sorted(group ^ {k for k in cited if k.endswith('-А')==bool(suffix)}):
                warn(cat,bib.get(k) or cited.get(k),k+(' — нет ссылки в тексте' if k in bib else ' — нет записи в списке'))
    full='\n'.join(t for t,_ in doc.values())
    for x,i in abbr.items():
        if not re.search(r'\('+x+r'\)|^'+x+r'\s+[-–—]',full,re.M):warn('Сокращения',i,'Не распознана расшифровка '+x)
    if other:
        for i,(t,_) in other.items():
            for v,m in values(t):
                if v not in nums:warn('Автореферат',i,'В основном тексте не найдено значение '+m[0],other)
            for k in citations(t):
                if cfg.get('country','BY')=='BY' and '-' in k and k not in bib:warn('Автореферат',i,'Сверьте номер публикации '+k,other)
        for term in ['цель','научная новизна','положения, выносимые на защиту']+([] if cfg.get('country','BY')!='BY' else ['основные научные результаты']):
            if term in full.lower() and not any(term in t.lower() for t,_ in other.values()):warn('Автореферат',0,'Не найдена формулировка «'+term+'» в автореферате')
    counts['Формулы с номером']=sum(k=='Формула' for k,n in defs)
    return counts,rows,doc

def gaps(matrix):
    if not matrix:return ['Матрица задач не заполнена']
    return [f'Задача {i} — '+', '.join(c for c,x in zip(COLS,row) if not x.strip()) for i,row in enumerate(matrix,1) if not all(x.strip() for x in row)]

def candidates(doc):
    result=[]
    active=False
    for i,(t,_) in doc.items():
        if re.search(r'задач[иауы] (?:исследования|работы)|следующие задачи|решить задачи',t,re.I):
            active=True
            if ':' not in t:continue
            t=t.split(':',1)[1]
        if active:
            if re.match(r'^(?:глава|научная новизна|объект|предмет|положения|личный вклад)',t,re.I):break
            for part in t.split(';'):
                item=re.sub(r'^\s*(?:\d+[.)]|[–—•-])?\s*','',part)
                if re.match(r'(?:разработать|обосновать|сравнить|изучить|провести|установить|оценить|исследовать|создать|предложить|определить|проанализировать|выявить|проверить|смоделировать|испытать|построить|выполнить)\b',item,re.I):
                    result.append([item,'','','',''])
    return result
