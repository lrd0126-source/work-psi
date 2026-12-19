"""Read the PLAN_LIST HTML export without opening it in Excel."""
from html.parser import HTMLParser
from datetime import date, timedelta
import re

class Rows(HTMLParser):
    def __init__(self):
        super().__init__()
        self.rows=[]
        self.row=None
        self.cell=None
    def handle_starttag(self, tag, attrs):
        if tag=='br' and self.cell is not None:
            self.cell.append('\n')
        if tag=='tr':
            self.row=[]
        if tag in ('td','th') and self.row is not None:
            self.cell=[]
    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)
    def handle_endtag(self, tag):
        if tag in ('td','th') and self.cell is not None:
            self.row.append(''.join(self.cell).strip())
            self.cell=None
        if tag=='tr' and self.row is not None:
            self.rows.append(self.row)
            self.row=None

def read_plan_list(path, day):
    raw=path.read_bytes()
    for encoding in ('utf-8-sig','cp949'):
        try:
            source=raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError('PLAN_LIST 내보내기 파일의 문자 형식을 읽지 못했습니다.')
    parser=Rows()
    parser.feed(source)
    rows=parser.rows
    if not rows or len(rows[0])<17 or rows[0][1].upper()!='P/NO' or rows[0][16]!='총재고':
        raise ValueError('PLAN_LIST의 B열 P/NO와 Q열 총재고를 확인해주세요.')
    first, dates, *data = rows
    if len(first)!=21 or len(dates)!=32 or not data or any(len(row)!=52 for row in data):
        raise ValueError('PLAN_LIST 표의 열 구성이 예상 양식과 다릅니다.')
    headers=[c.splitlines()[0] if c else '' for c in first[:19]]
    details=[c.splitlines()[1] if len(c.splitlines())>1 else None for c in first[:19]]
    date_values=[]
    for i,label in enumerate(dates[:-1]):
        expected=day+timedelta(days=i)
        if not re.fullmatch(r'\d{1,2}/\d{1,2}',label) or tuple(map(int,label.split('/')))!=(expected.month,expected.day):
            raise ValueError(f'PLAN_LIST 날짜 헤더가 기준일과 일치하지 않습니다: {label}')
        date_values.append((expected-date(1899,12,30)).days)
    def literal(v):
        return "'"+v if v else None
    def value(v):
        if re.fullmatch(r'[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?',v):
            n=v.replace(',','')
            return float(n) if '.' in n else int(n)
        return literal(v)
    result=[tuple(headers+[first[19]]+[None]*31+[first[-1]]),
            tuple(details+date_values+[dates[-1],None])]
    result.extend(tuple(value(v) if 2<=i<50 else literal(v) for i,v in enumerate(row)) for row in data)
    return tuple(result)

def replace_original(book, rows):
    sh=book.Worksheets('원본')
    if sh.ProtectContents:
        raise ValueError('원본 시트가 보호되어 있어 PLAN_LIST를 붙여넣을 수 없습니다.')
    sh.UsedRange.ClearContents()
    sh.Range(sh.Cells(1,1),sh.Cells(len(rows),len(rows[0]))).Value2=rows
    sh.Range('T2:AX2').NumberFormat='m/d'
