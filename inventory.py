"""Add plan inventory on dedicated rows so existing PSI inventory is preserved."""
from collections import defaultdict
from math import isfinite

MARKER = 'PSI_W_자동재고_v1'
FIELDS = ['품번','S7 W합계','S2 W합계','기존 Q합계','PLAN_LIST Q합계','기준재고 조정','추가 W합계','반영 Q합계','처리']

def part_key(value):
    return str(value or '').strip().upper()

def quantity(value):
    if value is None or value == '':
        return None
    if isinstance(value, bool):
        raise ValueError('논리값')
    if isinstance(value, str):
        value = float(value.strip().replace(',', ''))
    if not isinstance(value,(int,float)) or not isfinite(value) or abs(value)>=1_000_000_000:
        raise ValueError('잘못된 재고 또는 Excel 오류')
    return value

def read_stock(rows):
    sums, invalid = defaultdict(int), set()
    for row in rows[1:]:
        k=part_key(row[4])
        if not k:
            continue
        try:
            n=quantity(row[22])
        except (ValueError, OverflowError):
            invalid.add(k)
            continue
        if n is not None:
            sums[k]+=n
    return dict(sums), invalid

def plan_stock(original, s7, s2, plan=None):
    plan = plan or {}
    a,bad_a=s7
    b,bad_b=s2
    base=defaultdict(int)
    for p,v in original:
        k=part_key(p)
        if k:
            base[k]+=v if isinstance(v,(int,float)) and not isinstance(v,bool) and abs(v)<1e9 else 0
    additions, report={},[]
    for p in sorted(a.keys()|b.keys()|bad_a|bad_b|(plan.keys() & base.keys())):
        extra=''
        delta=plan[p]-base[p] if p in base and p in plan else 0
        if p in bad_a or p in bad_b:
            status='보류: W열 재고 오류'
        elif p not in base:
            status='보류: PSI 원본에 품번 없음'
        else:
            extra=a.get(p,0)+b.get(p,0)
            additions[p]=extra
            status='반영: S7/S2 모두 합산' if p in a and p in b else '반영'
        total=base[p]+delta+(extra if extra!='' else 0) if p in base else ''
        report.append(dict(zip(FIELDS,[p,a.get(p,''),b.get(p,''),base.get(p,''),plan.get(p,''),delta if p in base else '',extra,total,status])))
    return additions,report

def apply_stock(book,s7,s2,plan=None):
    sh=book.Worksheets('원본')
    if str(sh.Cells(1,2).Value2).strip().upper()!='P/NO' or str(sh.Cells(1,17).Value2).strip()!='총재고':
        raise ValueError('PSI 원본 시트의 B열 P/NO 또는 Q열 총재고 헤더를 확인해주세요.')
    last=int(sh.Cells(sh.Rows.Count,2).End(-4162).Row)
    if last<3:
        raise ValueError('PSI 원본 시트에 재고 데이터가 없습니다.')
    data=sh.Range(f'A3:Q{last}').Value2
    existing=[i for i,row in enumerate(data,3) if row[0]==MARKER]
    additions,report=plan_stock([(r[1],r[16]) for r in data if r[0]!=MARKER],s7,s2,plan)
    used=sh.UsedRange
    next_row=int(used.Row+used.Rows.Count)
    final_col=max(17,int(used.Column+used.Columns.Count-1))
    auto_rows=set(existing)
    def snapshot():
        return tuple(tuple(v for col,v in enumerate(row,1) if col not in (1,2,17))
                     if i in auto_rows else row
                     for i,row in enumerate(sh.Range(sh.Cells(1,1),sh.Cells(next_row-1,final_col)).Formula,1))
    before=snapshot()
    def verify_original():
        if snapshot()!=before:
            raise RuntimeError('원본 시트의 기존 값 또는 수식이 변경되어 저장을 중단했습니다.')
    rows=[(part,stock[part]) for stock in (s7[0],s2[0])
          for part in additions if part in stock]
    rows.extend((r['품번'],r['기준재고 조정']) for r in report if r['기준재고 조정'] not in ('',0))
    if len(rows)>len(existing) and next_row+len(rows)-len(existing)-1>sh.Rows.Count:
        raise ValueError('원본 시트에 자동 재고를 기록할 빈 행이 부족합니다.')
    for j,(part,n) in enumerate(rows):
        i=existing[j] if j<len(existing) else next_row+j-len(existing)
        sh.Cells(i,1).Value2=MARKER
        sh.Cells(i,2).Value2=part
        sh.Cells(i,17).Value2=float(n)
    for i in existing[len(rows):]:
        for col in (1,2,17):
            sh.Cells(i,col).ClearContents()
    verify_original()
    return report, verify_original
