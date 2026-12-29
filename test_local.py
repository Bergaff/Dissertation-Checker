from auditor import *
import unittest
cfg=dict(size=14,font='Times New Roman',line=18,indent=1.25,left=3,right=1.5,top=2,bottom=2,disabled=['Цвет текста'])
class AuditTest(unittest.TestCase):
    def setUp(self):
        self.c,self.rows,self.doc=analyze('Demo.docx',cfg,'Demo_abstract.docx')
    def test_examples(self):
        cats={r[0] for r in self.rows}
        for k in ('Размер шрифта','Интервал','Формулы','Сокращения','Единицы','Сверка чисел','Автореферат','Номера подписей','Ссылки на рисунки и таблицы'):
            self.assertIn(k,cats)
        self.assertNotIn('Цвет текста',cats)
        self.assertNotIn('Публикации автора',cats)
        self.assertNotIn('Библиография',cats)
        self.assertFalse(any('Рисунок 1.1' in x[2] for x in self.rows))
        self.assertTrue(any(x[1]=='Абзац 9' and 'АЦП' in x[3] for x in self.rows))
    def test_filters(self):
        self.assertFalse(analyze('Demo.docx',dict(cfg,disabled=list(RULES)+EXTRA))[1])
        self.assertTrue(any(r[0]=='Цвет текста' for r in analyze('Demo.docx',dict(cfg,disabled=[]))[1]))
    def test_citations(self):
        self.assertEqual(list(citations('[1–3; 5-А; 8, с. 9]')),['1','2','3','5-А','8'])
    def test_report(self):
        s=dict(cfg=cfg,name='<name>',ref='demo',counts=self.c,rows=self.rows,hidden=[])
        out=report(s,['Не проверено']*len(CHECKS),[],'<script>')
        self.assertIn('&lt;script&gt;',out)
        self.assertIn('99 %',out)
        self.assertNotIn('<name>',out)
    def test_candidates(self):
        found=candidates({1:('Задачи исследования:',False),2:('1. Оценить точность; 2. Разработать стенд.',False)})
        self.assertEqual(len(found),2)
    def test_matrix(self):
        self.assertTrue(gaps([['1','','3','4','5']]))
        self.assertFalse(gaps([COLS]))
class BatchTest(unittest.TestCase):
    def setUp(self):
        self.rows=['a','b','a','c','d','e']
        self.s=dict(rows=self.rows.copy(),hidden=[],history=[])
    def test_groups(self):
        hide_batch(self.s,['4','0','2'])
        self.assertEqual(self.s['rows'],['b','c','e'])
        hide_batch(self.s,['1','2'])
        self.assertEqual(self.s['hidden'],['a','a','d','c','e'])
        self.assertEqual(restore_batch(self.s),[1,2])
        self.assertEqual(self.s['rows'],['b','c','e'])
        self.assertEqual(restore_batch(self.s),[0,2,4])
        self.assertEqual(self.s['rows'],self.rows)
        self.assertEqual(self.s['hidden'],[])
    def test_all_empty(self):
        hide_batch(self.s,[])
        self.assertEqual(restore_batch(self.s),[])
        hide_batch(self.s,range(6))
        self.assertFalse(self.s['rows'])
        restore_batch(self.s)
        self.assertEqual(self.s['rows'],self.rows)
class FilterTest(unittest.TestCase):
    rows=[('Поля','Раздел 3','левое',''),('Интервал','Абзац 10','Проверить','Прибор'),('Шрифт','Абзац 2','Размер','Расчёт'),('Шрифт','Абзац 5','Размер','Прибор')]
    def test_compound(self):
        self.assertEqual(visible_indices(self.rows,{0:{'Интервал','Шрифт'},3:'ПРИБОР'}),[1,3])
        self.assertEqual(visible_indices(self.rows,{1:'абзац',2:'разм',3:'расчет'}),[2])
        self.assertEqual(visible_indices(self.rows,{2:'несуществующий'}),[])
    def test_filtered_delete(self):
        s=dict(rows=self.rows.copy(),hidden=[],history=[])
        ids=visible_indices(s['rows'],{1:'Абзац'},(1,False))
        self.assertEqual(ids,[2,3,1])
        hide_batch(s,ids[:2])
        self.assertEqual(s['rows'],self.rows[:2])
        restore_batch(s)
        self.assertEqual(s['rows'],self.rows)
if __name__=='__main__':unittest.main()
