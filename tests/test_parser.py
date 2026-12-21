import contextlib
import csv
import io
import tempfile
import time
import unittest
from pathlib import Path
from docx import Document
from make_fixture import table, add, gray, build
from parser import parse_docx, write_csv, main, HEADER, DAYS

class ParserTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory()
        self.root=Path(self.tmp.name)
        self.d,self.t=table()
    def tearDown(self): self.tmp.cleanup()
    def row(self,day='пн',pair='1',week='1',subject='Математика',typ='лекція',teacher='Викладач А'):
        return [day,pair,week,subject,typ,teacher,'','','']
    def save(self):
        p=self.root/'schedule.docx'; self.d.save(p); return p
    def result(self): return parse_docx(self.save())
    def test_01_week1_reference(self):
        p=self.root/'demo.docx'
        build('data/week1.csv',p)
        rows,summary=parse_docx(p)
        out=self.root/'out.csv'; write_csv(out,rows)
        self.assertEqual(out.read_bytes(),Path('data/week1.csv').read_bytes())
        self.assertEqual(summary['I'],14)
    def test_02_day_pair(self):
        row=self.row('вт','3'); add(self.t,row)
        self.assertEqual(self.result()[0],[row])
    def test_03_weeks(self):
        expected=[self.row('ср','2','1'),self.row('ср','2','2','Інформатика')]
        for r in expected: add(self.t,r)
        self.assertEqual(self.result()[0],expected)
    def test_04_merge(self):
        r=self.row(week=''); add(self.t,r)
        rows,s=self.result()
        self.assertEqual(rows,[r]); self.assertEqual((s['I'],s['II']),(1,1))
    def test_05_empty_gray(self):
        for j in range(2,8): gray(self.t.cell(1,j))
        for j in range(2,6): gray(self.t.cell(2,j))
        self.t.cell(1,2).text='Не переносити (лекція)'
        self.assertEqual(self.result()[0],[])
    def test_06_parse_multiline(self):
        c=add(self.t,self.row(subject='Українська мова (за професійним спрямуванням)'))
        c.text+='\nhttps://example.invalid/meeting\nPasscode: TEST'
        self.assertEqual(self.result()[0],[self.row(subject='Українська мова (за професійним спрямуванням)')])
    def test_07_groups_flows(self):
        add(self.t,self.row(day='пн')).text+='\nгрупа: Інша'
        add(self.t,self.row(day='вт')).text+='\nгрупа: ІПЗ-26-1'
        add(self.t,self.row(day='ср')).text+='\nпотік: Невідомий'
        rows,s=self.result()
        self.assertEqual(rows,[self.row(day='вт')]); self.assertEqual(len(s['ручна перевірка']),1)
    def test_08_ambiguity(self):
        self.t.cell(1,2).text='Без визначеного виду'
        rows,s=self.result(); self.assertEqual(rows,[]); self.assertEqual(len(s['ручна перевірка']),1)
    def test_09_csv_utf8_20(self):
        expected=[]
        for d in DAYS[:5]:
            for p in range(1,5):
                r=self.row(d,str(p),subject='Інформаційні технології')
                expected.append(r); add(self.t,r)
        rows,_=self.result(); self.assertEqual(rows,expected)
        out=self.root/'out.csv'; write_csv(out,rows)
        with out.open(encoding='utf-8',newline='') as f: actual=list(csv.reader(f))
        self.assertEqual(actual,[HEADER,*expected]); self.assertTrue(all(len(r)==9 for r in actual))
    def test_10_invalid_5(self):
        files=[self.root/x for x in ['missing.docx','bad.docx','empty.docx','wrong.txt','wrong_table.docx']]
        files[1].write_bytes(b'not a zip'); files[2].write_bytes(b''); files[3].write_text('text')
        Document().save(files[4])
        for p in files:
            with self.subTest(p=p.name), contextlib.redirect_stderr(io.StringIO()) as err:
                self.assertEqual(main([str(p),str(self.root/'out.csv')]),2); self.assertIn('Помилка',err.getvalue())
    def test_11_summary_collision(self):
        add(self.t,self.row(teacher='')); p=self.save()
        copy=Document(p); from copy import deepcopy
        copy._element.body.append(deepcopy(copy.tables[0]._tbl)); copy.save(p)
        rows,s=parse_docx(p); self.assertEqual(len(rows),2); self.assertEqual(s['накладки'],[['пн','1','1']]); self.assertGreater(s['порожніх полів'],0)
    def test_12_performance_deterministic(self):
        for d in DAYS:
            for p in range(1,7):
                for w in ('1','2'): add(self.t,self.row(d,str(p),w))
        p=self.save(); results=[]; times=[]
        for i in range(5):
            start=time.perf_counter(); rows,_=parse_docx(p)
            o=self.root/f'result-{i}.csv'; write_csv(o,rows); times.append(time.perf_counter()-start)
            results.append(o.read_bytes()); self.assertEqual(len(rows),72)
        self.assertTrue(all(t<=5 for t in times)); self.assertEqual(len(set(results)),1)
        print('TC-12 seconds:',', '.join(f'{t:.4f}' for t in times))
    def test_13_horizontal_merge(self):
        self.t.cell(1,2).merge(self.t.cell(1,3)).text='Невідомі дні (лекція)'
        rows,s=self.result()
        self.assertEqual(rows,[]); self.assertGreaterEqual(len(s['ручна перевірка']),1)
    def test_14_unlabeled_group(self):
        add(self.t,self.row(teacher='ІПЗ-26-9'))
        rows,s=self.result()
        self.assertEqual(rows,[]); self.assertEqual(len(s['ручна перевірка']),1)

if __name__=='__main__': unittest.main()
