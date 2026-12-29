"""Recognize manuscript zones before running ordinary paragraph checks."""
import re

W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
CATEGORIES=['Титульный лист','Структурные заголовки','Заголовки глав','Разделы','Подразделы']
TITLE,PART,CHAPTER,SECTION,SUB=CATEGORIES
BY_PARTS={'содержание','термины и определения','перечень сокращений и обозначений',
          'введение','общая характеристика работы','заключение','список использованных источников','приложение'}
RU_PARTS={'оглавление','введение','заключение','список литературы','приложения','список сокращений и условных обозначений'}
NUM=re.compile(r'^(\d+(?:\.\d+){0,2})(\.?)(?:\s+|$)(.*)$')
CH=re.compile(r'^глава\s+(\d+)(\.?)(?:\s+|$)(.*)$',re.I|re.S)
OFF={'false','off','0','none'}

def clean(text):
    return ' '.join(text.lower().replace('ё','е').split()).rstrip('.').strip()

def text_of(p):
    return ''.join((n.text or '') if n.tag==W+'t' else '\n' if n.tag in (W+'br',W+'cr') else ' ' if n.tag==W+'tab' else '' for n in p.iter()).strip()

def check_title(items, country, emit):
    first=items[0][0]
    last=items[-1][0]
    text=' '.join(clean(t) for i,t in items)
    def anchor(pattern,default=first):
        return next((i for i,t in items if re.search(pattern,clean(t))),default)
    degree=anchor('соискани|диссертац')
    def require(pattern,what,where):
        if not re.search(pattern,text):
            emit(TITLE,where,'Не распознано на титульном листе — '+what+'. Сверьте с формой.')
    require(r'университет|институт|академи|организац|центр|учреждени|лаборатори|общество|фг[абк]|фгбу','наименование организации',first)
    require(r'(?:кандидата|доктора)\s+.{2,65}?\s+наук','степень и отрасль науки',degree)
    require(r'\b\d{1,2}\.\d{1,2}\.\d{1,2}\b','шифр специальности',anchor('специальност',degree))
    require(r'научн\w*\s+(?:руководител|консультант)','научный руководитель или консультант',anchor('руководител|консультант',last))
    candidates=[(i,t) for i,t in items if i<degree and not re.search(
        r'удк|на правах рукописи|университет|институт|академи|министерств|образовани|центр|лаборатори|организац',clean(t))]
    person=next((i for i,t in candidates if re.fullmatch(
        r'[А-ЯЁA-Z][а-яёА-ЯЁA-Za-z-]+(?:\s+[А-ЯЁA-Z][а-яёА-ЯЁA-Za-z-]+){1,3}',t)),None)
    if person is None:
        emit(TITLE,anchor('удк|на правах рукописи'),'Проверьте полное имя автора. ФИО отдельной строкой не распознано.')
    elif not any(i>person and len(t)>5 for i,t in candidates):
        emit(TITLE,person,'Между ФИО и сведениями о степени не распознано название работы.')
    require(r'\b(?:19|20)\d{2}\b','год',last)
    if country=='BY':
        require(r'удк\s*[:№]?\s*\d','индекс УДК',anchor('удк'))
        require('диссертаци','вид работы',degree)
        if 'объект авторского права' in text:
            emit(TITLE,anchor('объект авторского права'),'Пометка «Объект авторского права» предусмотрена для обложки автореферата.')
    if country=='RU':
        require('на правах рукописи','статус «На правах рукописи»',first)
    for i,t in items:
        if re.search(r'_{4,}|\[(?:фио|город|год|название|тема)\]',t,re.I):
            emit(TITLE,i,'Возможно, осталось незаполненное поле шаблона.')
    if re.fullmatch(r'(?:19|20)\d{2}\s*г?\.?',items[-1][1],re.I) and (
            len(items)<2 or not re.fullmatch(r'[А-ЯЁA-Z][а-яёА-ЯЁA-Za-z -]{1,45}',items[-2][1])):
        emit(TITLE,last,'Проверьте, указано ли место подготовки работы рядом с годом.')
    details='Сверьте с формой ФИО, точную тему, название специальности, данные руководителя, место и год.'
    if country=='BY':details+=' Проверьте подписи на первом и последнем листах и год предварительной экспертизы.'
    else:details+=' Проверьте отсутствие номера на титульной странице.'
    emit(TITLE,first,'Вручную. '+details)

def inspect_layout(body,cfg,sm,props,attr,cells,emit):
    country=cfg.get('country','BY')
    by=country=='BY'
    parts=BY_PARTS if by else RU_PARTS if country=='RU' else set()
    named={clean(t) for t in cfg.get('headings',[])}
    data={}
    pages=set()
    toc=set()
    pending=True
    for i,p in enumerate(body.iter(W+'p'),1):
        t=text_of(p)
        pc=props(p,'pPr')
        style=attr(pc,'pStyle')
        name=sm[style].find(W+'name') if style in sm else None
        label=(style or '')+' '+(name.get(W+'val','') if name is not None else '')
        if re.search(r'(?:^|\s)(?:toc|оглавление)\s*\d+',label,re.I) or re.search(r'(?:\.{3,}|…{2,})\s*\d+$',t) or (
                p.find('.//'+W+'tab') is not None and re.search(r'\s\d+$',t)):
            toc.add(i)
        def page_break(node):
            return node.tag==W+'lastRenderedPageBreak' or (node.tag==W+'br' and node.get(W+'type')=='page')
        flag=next((x.find(W+'pageBreakBefore') for x in pc if x.find(W+'pageBreakBefore') is not None),None)
        if flag is not None and flag.get(W+'val','1') not in OFF:pending=True
        started=False
        for n in p.iter():
            if page_break(n):pending=True
            if n.tag==W+'t' and (n.text or '').strip() and not started:
                if pending:pages.add(i)
                started=True;pending=False
        section=p.find(W+'pPr/'+W+'sectPr')
        if section is not None:
            kind=section.find(W+'type')
            if kind is None or kind.get(W+'val') in ('nextPage','oddPage','evenPage'):pending=True
        if t:data[i]=(p,t,pc,label)
    # Only treat an initial block as a cover when there is supporting evidence.
    title=[]
    for i,(p,t,pc,label) in data.items():
        if title and (i in pages or clean(t) in parts|named or CH.match(t)):break
        if not title and (clean(t) in parts|named or CH.match(t)):break
        if len(title)>=60:break
        if title and re.search(r'\b(?:19|20)\d{2}\s*г?\.?$',title[-1][1]) and any(
                re.search(r'соискание|руководитель|консультант',clean(v)) for _,v in title):break
        title.append((i,t))
    prefix=' '.join(clean(t) for i,t in title)
    if not re.search(r'\bудк\b|на правах рукописи|соискание ученой степени|научный руководитель',prefix) and not any(clean(t)=='диссертация' for _,t in title):
        title=[]
    if len(title)==len(data) and len(title)>20 and not any(re.search(r'\b(?:19|20)\d{2}\b',t) for _,t in title):
        title=[]
    if country!='CUSTOM' and data:
        if title:check_title(title,country,emit)
        else:emit(TITLE,next(iter(data)),'Не удалось определить титульный лист. Проверьте его наличие и границу первой страницы.')
    excluded=toc|{i for i,_ in title}
    special=set(excluded)
    toc_titles={}
    for i in sorted(toc):
        if i not in data:continue
        row=re.sub(r'(?:\.{2,}|…|\s)+\d+\s*$','',data[i][1]).strip()
        match=NUM.match(row)
        if match and match[3] and '.' in match[1]:
            toc_titles[match[1]]=(i,match[3])
    awaiting=None
    chapter=None
    section=None
    last={}
    spacing_checked=False
    bibliography=False
    for i,(p,t,pc,label) in data.items():
        if i in excluded or p in cells:continue
        low=clean(t)
        if low in ('список литературы','список использованных источников','библиографический список'):
            bibliography=True
        elif low in ('приложение','приложения'):bibliography=False
        m=CH.match(t)
        num=NUM.match(t)
        outline=attr(pc,'outlineLvl')
        sty=re.search(r'(?:heading|заголовок)\s*([1-9])',label,re.I)
        level=int(outline)+1 if outline and outline.isdigit() and int(outline)<9 else int(sty[1]) if sty else None
        rc=props(p,'rPr')
        runs=[r for r in p.iter(W+'r') if any((n.text or '').strip() for n in r.iter(W+'t'))]
        def enabled(run,key):
            direct=run.find(W+'rPr')
            chain=([direct] if direct is not None else [])+rc
            for obj in chain:
                field=obj.find(W+key)
                if field is not None:return field.get(W+'val','1') not in OFF
            return False
        continuation=False
        abbreviations=re.fullmatch(r'(?:перечень|список) (?:условных )?сокращений(?: и (?:условных )?(?:обозначений|объяснений|пояснений))?',low)
        if low in parts or abbreviations or re.fullmatch(r'приложение\s+[а-яa-z]',low):
            group=PART
        elif m:
            group=CHAPTER
        elif awaiting and not num and low not in named and (level or t.isupper() or (len(t)<100 and not t.endswith(('.',':',';')))):
            group=CHAPTER
            continuation=True
        elif low in named:
            special.add(i)
            awaiting=None
            continue
        elif bibliography:continue
        elif num and num[3] and (level or (not num[2] and '.' in num[1] and len(t)<220 and (not t.endswith('.') or len(t)<100)) or
                (runs and enabled(runs[0],'b') and len(t)<220)):
            group=(CHAPTER,SECTION,SUB)[num[1].count('.')]
            if not by and '.' not in num[1]:group=SECTION
        elif level and level<=3:
            group=(CHAPTER,SECTION,SUB)[level-1]
        else:
            if awaiting:emit(CHAPTER,awaiting,'Проверьте наличие названия главы после номера.')
            awaiting=None
            continue
        special.add(i)
        if awaiting and not continuation:emit(CHAPTER,awaiting,'После номера не найдено отдельное название главы.')
        awaiting=None
        if country=='CUSTOM':continue
        def issue(message):
            emit(group,i,message)
        if m:
            n=int(m[1])
            if by and chapter is None and n!=1:issue('Проверьте начало нумерации глав с единицы.')
            chapter=n;section=None
            if not m[3] and by:awaiting=i
            if by and m[2]:issue('После номера главы точка не ставится.')
            if by and m[3] and not re.search(r'\d\.?[ \t]*\n',t):
                issue('Название главы должно начинаться со следующей строки после номера.')
        if t.endswith('.') and not (m and m[2] and not m[3]):issue('Уберите точку в конце заголовка.')
        if '\u00ad' in t or re.search(r'[-‐]\s*\n',t) or p.find('.//'+W+'softHyphen') is not None:
            issue('Проверьте перенос слова в заголовке.')
        top=group in (PART,CHAPTER) or (not by and group==SECTION and ((num and '.' not in num[1]) or level==1))
        if not by or group in (PART,CHAPTER):
            if attr(pc,'jc')!='center':issue('Проверьте выравнивание заголовка по центру.')
        if top and not continuation and i not in pages:
            issue('Не обнаружено начало новой страницы. Проверьте пагинацию в Word.')
        if not spacing_checked and group!=PART:
            spacing_checked=True
            issue('Вручную. Сверьте отбивку заголовков от текста '+('в один межстрочный интервал.' if by else 'в три интервала.'))
        if num and num[1] in toc_titles:
            toc_i,entry=toc_titles[num[1]]
            if clean(entry)!=clean(num[3]):
                issue(f'Название {num[1]} отличается от оглавления (абзац {toc_i}): «{entry[:95]}».')
        if not by:continue
        if group in (PART,CHAPTER):
            if t!=t.upper() and not (runs and all(enabled(r,'caps') for r in runs)):
                issue('Используйте прописные буквы.')
        if runs and not all(enabled(r,'b') for r in runs):issue('Проверьте полужирное начертание всего заголовка.')
        if group!=CHAPTER and any(enabled(r,'u') for r in runs):issue('Уберите подчёркивание заголовка.')
        if group in (SECTION,SUB):
            title_text=num[3] if num else t
            first=re.search(r'[^\W\d_]',title_text)
            if first and first[0].islower():issue('Начните название с прописной буквы.')
            auto=any(x.find(W+'numPr') is not None for x in pc)
            indent=attr(pc,'ind','firstLine')
            if not auto and (not indent or abs(int(indent)*2.54/1440-cfg.get('indent',1.25))>0.06):
                issue(f'Проверьте абзацный отступ заголовка — {cfg.get("indent",1.25):g} см.')
            if not num:
                if not auto:issue('Не найден номер вида '+('1.1' if group==SECTION else '1.1.1')+'.')
                continue
            if num[2]:issue('Уберите точку после номера заголовка.')
            levels=tuple(map(int,num[1].split('.')))
            if chapter and levels[0]!=chapter:issue(f'Номер не соответствует текущей главе {chapter}.')
            if len(levels)==2:section=levels
            elif section and levels[:2]!=section:issue('Номер подраздела не соответствует текущему разделу.')
            elif not section:issue('Не распознан родительский раздел для этого подраздела.')
            expected=last.get(levels[:-1],0)+1
            if levels[-1]!=expected:
                issue('Проверьте последовательность. Ожидался номер '+'.'.join(map(str,levels[:-1]+(expected,))))
            last[levels[:-1]]=levels[-1]
    if awaiting:emit(CHAPTER,awaiting,'Проверьте наличие названия главы после номера.')
    return special,excluded
