"""Generate an anonymized DOCX with the exact observed 8-column layout."""
import csv
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from parser import DAYS

LABELS=['Пара','Час','Понеділок','Вівторок','Середа','Четвер','П’ятниця','Субота']
NUM=['І','ІІ','ІІІ','ІV','V','VІ']
TIMES=['08:30-09:50','10:00-11:20','11:40-13:00','13:10-14:30','14:40-16:00','16:10-17:30']

def table():
    d=Document()
    t=d.add_table(rows=13,cols=8)
    for c,label in zip(t.rows[0].cells,LABELS): c.text=label
    for i in range(6):
        r=2*i+1
        t.cell(r,0).merge(t.cell(r+1,0)).text=NUM[i]
        t.cell(r,1).merge(t.cell(r+1,1)).text=TIMES[i]
    return d,t

def add(t,row):
    day,pair,week,subject,kind,teacher,*_=row
    i=2*int(pair)-1; j=DAYS.index(day)+2
    c=t.cell(i+(week=='2'),j) if week else t.cell(i,j).merge(t.cell(i+1,j))
    c.text=f'{subject}\n({kind})'+(f'\n{teacher}' if teacher else '')
    return c

def gray(cell):
    shd=OxmlElement('w:shd'); shd.set(qn('w:fill'),'C0C0C0'); cell._tc.tcPr.append(shd)

def build(source,dest):
    d,t=table()
    with open(source,encoding='utf-8',newline='') as f:
        for row in list(csv.reader(f))[1:]: add(t,row)
    d.save(dest)

if __name__=='__main__':
    build(Path('data/week1.csv'),Path('data/week1_demo.docx'))
