import tempfile
import unittest
from pathlib import Path
from xml.sax.saxutils import escape
from zipfile import ZipFile

from core import analyze
from profiles import BY, RU, CUSTOM, config
from structure import CATEGORIES, TITLE, PART, CHAPTER, SECTION, SUB


def para(text, props='', font=''):
    inner='</w:t><w:br/><w:t>'.join(escape(t) for t in text.split('\n'))
    return f'<w:p><w:pPr>{props}</w:pPr><w:r><w:rPr>{font}</w:rPr><w:t>{inner}</w:t></w:r></w:p>'

CENTER='<w:jc w:val="center"/>'
BREAK='<w:pageBreakBefore/>'
BOLD='<w:b/>'
INDENT='<w:ind w:firstLine="709"/>'
STYLE='<w:pStyle w:val="H2"/>'
STYLES='<w:style w:type="paragraph" w:styleId="H2"><w:name w:val="Heading 2"/><w:pPr>'+INDENT+'</w:pPr><w:rPr>'+BOLD+'</w:rPr></w:style>'
NS='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


class StructureTests(unittest.TestCase):
    def scan(self,body,profile=BY,disabled=()):
        with tempfile.TemporaryDirectory() as d:
            f=Path(d)/'case.docx'
            with ZipFile(f,'w') as z:
                z.writestr('word/document.xml',f'<w:document {NS}><w:body>{body}</w:body></w:document>')
                z.writestr('word/styles.xml',f'<w:styles {NS}>{STYLES}</w:styles>')
            return analyze(f,config(profile,disabled))[1]

    def test_title_boundaries(self):
        title=para('Университет '+'медицинской техники '*6,'','<w:sz w:val="32"/>')
        title+=''.join(para(t) for t in ['УДК 621.3','Иванов Иван Иванович','СИСТЕМА ИЗМЕРЕНИЯ',
            'Диссертация на соискание ученой степени кандидата технических наук',
            'по специальности 05.11.17','Научный руководитель','Минск 2026'])
        rows=self.scan(title+para('ВВЕДЕНИЕ',BREAK+CENTER,BOLD)+para('Текст исследования '*8,'','<w:sz w:val="20"/>'))
        self.assertEqual([r[1] for r in rows if r[0]=='Размер шрифта'],['Абзац 10'])
        self.assertTrue(all('Вручную' in r[2] for r in rows if r[0]==TITLE))

    def test_countries(self):
        body=para('Диссертация')+para('Введение',BREAK+CENTER)
        by=self.scan(body)
        ru=self.scan(body,RU)
        self.assertTrue(any(r[0]==TITLE and 'УДК' in r[2] for r in by))
        self.assertFalse(any('УДК' in r[2] for r in ru))
        self.assertTrue(any('на правах рукописи' in r[2].lower() for r in ru))
        self.assertFalse(any(r[0]==PART for r in ru))
        self.assertTrue(any(r[0]==PART and 'прописные' in r[2] for r in by))

    def test_correct_split_chapter_and_styles(self):
        body=para('ВВЕДЕНИЕ',CENTER,BOLD)+para('ГЛАВА 1',BREAK+CENTER,BOLD)+para('МЕТОДЫ',CENTER,BOLD)
        body+=para('1.1 Стенд',STYLE)+para('1.1.1 Датчики',INDENT,BOLD)
        self.assertFalse([r for r in self.scan(body) if r[0] in CATEGORIES[1:] and 'Вручную' not in r[2]])

    def test_embedded_line_break_and_wrong_subsection(self):
        rows=self.scan(para('ГЛАВА 1\nИЗМЕРЕНИЯ',CENTER,BOLD)+para('1.1 Стенд',STYLE)+
                       para('1.2.3. параметры.',STYLE,'<w:b w:val="0"/><w:u w:val="single"/>'))
        errors=' '.join(r[2] for r in rows if r[0]==SUB and r[1]=='Абзац 3')
        for part in ['полужирное','подчёркивание','прописной','после номера','текущему разделу','конце']:
            self.assertIn(part,errors)
        self.assertFalse(any('следующей строки' in r[2] for r in rows))

    def test_toc(self):
        body=para('СОДЕРЖАНИЕ',CENTER,BOLD)+para('1.1 Другое название ....... 11')+para('1.1 Стенд',STYLE)
        rows=self.scan(body)
        self.assertTrue(any(r[0]==SECTION and 'отличается' in r[2] and r[1]=='Абзац 3' for r in rows))
        self.assertFalse(any(r[1]=='Абзац 2' for r in rows))

    def test_filters_and_custom(self):
        body=para('ГЛАВА 1 Методы')+para('1.1.1 заголовок')
        for rows in [self.scan(body,disabled=CATEGORIES),self.scan(body,CUSTOM)]:
            self.assertFalse(any(r[0] in CATEGORIES for r in rows))

    def test_appendix_captions(self):
        title='Сводные результаты контрольных измерений на испытательном стенде за три последовательных периода'
        body=para('См. таблицу Г.2 и рисунок Д.1.')+para('Таблица Г.2. '+title)+para('Рисунок Д.1 — '+title)
        body+=para('Продолжение таблицы Г.2 — '+title)+para(title)
        for profile in (BY,RU):
            rows=self.scan(body,profile)
            self.assertFalse([r for r in rows if r[0] in ('Ссылки на рисунки и таблицы','Номера подписей')])
            self.assertEqual([r[1] for r in rows if r[0]=='Абзацный отступ'],['Абзац 5' if profile==BY else 'Документ'])

    def test_appendix_number_groups(self):
        body=''.join(para(x) for x in ('Таблица 2 — Описание','Таблица Г.2 — Описание',
             'Таблица А.1 — Описание','Таблица Г.3 — Описание','Таблица Г.3 — Повтор',
             'Окончание таблицы Г.3','Таблица Г.2 содержит данные измерений.'))
        rows=self.scan(body)
        self.assertEqual([r[1] for r in rows if r[0]=='Номера подписей'],['Абзац 5'])
        self.assertFalse([r for r in rows if r[0]=='Ссылки на рисунки и таблицы' and 'Г.2' in r[2]])

    def test_caption_with_tab(self):
        label=para('Таблица#Б.1 – '+'Показатели измерений '*5).replace('#','</w:t><w:tab/><w:t>')
        rows=self.scan(label+para('Данные в табл. Б.1.'))
        self.assertFalse([r for r in rows if r[0] in ('Абзацный отступ','Ссылки на рисунки и таблицы')])

    def test_abbreviations_heading(self):
        rows=self.scan(para('Перечень сокращений и объяснений','<w:outlineLvl w:val="0"/>'))
        self.assertTrue(any(r[0]==PART for r in rows))
        self.assertFalse(any(r[0]==CHAPTER for r in rows))

    def test_navigation(self):
        cs=Path('Addin.cs').read_text(encoding='utf-8')
        self.assertIn('list.MouseClick+=',cs)
        self.assertIn('Control.ModifierKeys!=Keys.None',cs)
        self.assertIn('Navigate(true)',cs)
        self.assertNotIn('list.DoubleClick+=',cs)
        self.assertIn("'structure.py'",Path('setup_word.py').read_text())

if __name__=='__main__':unittest.main()
