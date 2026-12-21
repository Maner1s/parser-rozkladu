"""Minimal DOCX -> CSV parser for the LR2 'Пари' contract."""
import argparse
import csv
import json
import re
import sys
from collections import Counter
from pathlib import Path
from zipfile import BadZipFile
from docx import Document
from docx.oxml.ns import qn
from docx.opc.exceptions import PackageNotFoundError
from lxml.etree import XMLSyntaxError

HEADER = ['день','пара','тиждень','дисципліна','вид','викладач','курс','Zoom','доступ']
DAYS = ['пн','вт','ср','чт','пт','сб']
LONG_DAYS = ['понеділок','вівторок','середа','четвер',"п'ятниця",'субота']
ROMAN = dict(zip(['I','II','III','IV','V','VI'],range(1,7)))
TYPE = re.compile(r'\((лекція|практична|лабораторна|семінар)\)', re.I)

def norm(s):
    return ' '.join(s.lower().replace('’',"'").replace('ʼ',"'").split())

def pair_number(s):
    s = s.strip().upper().translate(str.maketrans({'І':'I','І':'I','Ⅴ':'V'}))
    if s in ROMAN: return ROMAN[s]
    if s.isdigit() and 1 <= int(s) <= 6: return int(s)
    raise ValueError('Невідомий номер пари')

def empty(cell):
    shade = cell._tc.tcPr.find(qn('w:shd'))
    fill = shade.get(qn('w:fill'), '') if shade is not None else ''
    gray = bool(re.fullmatch('[0-9a-fA-F]{6}',fill)) and fill[:2].lower()==fill[2:4].lower()==fill[4:].lower() and fill[:2].lower() not in ('ff','00')
    return not cell.text.strip() or gray

def decode(text, group, flows):
    """Return (subject, type, teacher) or None for another group. Reject ambiguity."""
    lines = [x.strip() for x in text.splitlines() if x.strip()]
    kept = []
    for line in lines:
        if re.match(r'^(https?://|meeting\b|passcode\b|password\b|zoom\b|код доступу\b)',line,re.I):
            continue
        m=re.fullmatch(r'(група|потік)\s*:\s*(.+)',line,re.I)
        if m:
            names={x.strip().casefold() for x in re.split(r'[,;]',m[2])}
            if m[1].lower()=='група':
                if group.casefold() not in names: return None
            elif not names.intersection(flows):
                raise ValueError('Невідомий потік')
        else: kept.append(line)
    full='\n'.join(kept)
    matches=list(TYPE.finditer(full))
    if len(matches)!=1: raise ValueError('Неоднозначний вид заняття')
    m=matches[0]
    subject=' '.join(full[:m.start()].strip().split())
    tail=full[m.end():].strip().lstrip(',;').strip()
    if re.fullmatch(r'[А-ЯІЇЄҐA-Z]{2,}-\d{2}-\d+', tail, re.I):
        raise ValueError('Непозначена група; потрібна ручна перевірка')
    if not subject or len(tail.splitlines())>1: raise ValueError('Неоднозначна назва або викладач')
    return subject,m[1].lower(),tail

def parse_docx(path, group='ІПЗ-26-1', flows=()):
    try:
        if Path(path).suffix.lower()!='.docx': raise ValueError('Очікується .docx')
        doc=Document(path)
    except (OSError, ValueError, BadZipFile, PackageNotFoundError, XMLSyntaxError, KeyError) as exc:
        raise ValueError('Не вдалося прочитати DOCX') from exc
    tables=[t for t in doc.tables if len(t.columns)==8 and t.rows and [norm(c.text) for c in t.rows[0].cells]==['пара','час',*LONG_DAYS]]
    if not tables: raise ValueError('Не знайдено таблиці Пара/Час/Пн–Сб')
    records, review = [], []
    for table in tables:
        if (len(table.rows)-1)%2: raise ValueError('Непарна кількість рядків тижнів')
        for k in range(1,len(table.rows),2):
            top,bottom=table.rows[k].cells,table.rows[k+1].cells
            if len(top)!=8 or len(bottom)!=8 or pair_number(top[0].text)!=pair_number(bottom[0].text):
                raise ValueError('Неправильна пара рядків')
            pair=pair_number(top[0].text)
            for j,day in enumerate(DAYS,2):
                merged=top[j]._tc is bottom[j]._tc
                cells=[('',top[j])] if merged else [('1',top[j]),('2',bottom[j])]
                for week,cell in cells:
                    if empty(cell): continue
                    if cell._tc.grid_span > 1:
                        review.append({'день':day,'пара':pair,'тиждень':week,'причина':'Горизонтальне об’єднання: день неоднозначний'})
                        continue
                    try:
                        decoded=decode(cell.text,group,{x.casefold() for x in flows})
                    except ValueError as exc:
                        review.append({'день':day,'пара':pair,'тиждень':week,'причина':str(exc)})
                        continue
                    if decoded is not None: records.append([day,str(pair),week,*decoded,'','',''])
    records.sort(key=lambda r:(DAYS.index(r[0]),int(r[1]),r[2]))
    slots=Counter((r[0],r[1],w) for r in records for w in ([r[2]] if r[2] else ['1','2']))
    summary={'записів':len(records),'I':sum(r[2] in ('1','') for r in records),
             'II':sum(r[2] in ('2','') for r in records),'порожніх полів':sum(not v for r in records for v in r),
             'накладки':[list(k) for k,v in slots.items() if v>1], 'ручна перевірка':review}
    return records, summary

def write_csv(path, rows):
    with open(path,'w',encoding='utf-8',newline='') as f:
        writer=csv.writer(f,lineterminator='\n')
        writer.writerow(HEADER); writer.writerows(rows)

def main(argv=None):
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('input',type=Path); p.add_argument('output',type=Path)
    p.add_argument('--group',default='ІПЗ-26-1'); p.add_argument('--flow',action='append',default=[])
    args=p.parse_args(argv)
    try:
        rows,summary=parse_docx(args.input,args.group,args.flow)
        write_csv(args.output,rows)
    except (ValueError,OSError) as exc:
        print('Помилка:',exc,file=sys.stderr); return 2
    print(json.dumps(summary,ensure_ascii=False))
    return 0

if __name__=='__main__':
    sys.exit(main())
