"""XF 생산계획/BOM 연결. Excel 없이 검증할 수 있는 데이터 처리 규칙."""
from collections import defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
import re
from rules import number, as_date

def round_excel(value):
    return int(Decimal(str(value)).quantize(Decimal('1'), rounding=ROUND_HALF_UP))

def norm(v):
    return str(v or '').strip().upper()

def serial(d):
    return (d - date(1899, 12, 30)).days

def col(n):
    out = ''
    while n:
        n, k = divmod(n-1, 26)
        out = chr(65+k) + out
    return out

def header_day(v, base):
    d = as_date(v)
    if d:
        return d
    text = str(v or '').strip()
    full = re.fullmatch(r'(\d{4})[./-](\d{1,2})[./-](\d{1,2})', text)
    if full:
        try: return date(*(int(x) for x in full.groups()))
        except ValueError: return None
    m = re.fullmatch(r'(\d{1,2})[./-](\d{1,2})', text)
    if not m:
        return None
    candidates = []
    for y in (base.year-1, base.year, base.year+1):
        try: candidates.append(date(y, int(m[1]), int(m[2])))
        except ValueError: pass
    return min(candidates, key=lambda x: abs((x-base).days)) if candidates else None

def header_name(v):
    return re.sub(r'[^A-Z0-9가-힣]', '', norm(v))

class PlanHeaderNotFound(ValueError):
    pass

def plan_layout(rows):
    """Detect semantic headers independently of their column positions.

    Inspect the first 50 rows. Dates can share the key header row or sit
    within two rows of it. PMS takes precedence if Model.Suffix also exists.
    """
    # Excel COM returns a scalar, rather than a 2D tuple, for a one-cell
    # UsedRange. Blank separator sheets therefore return None here.
    if not isinstance(rows, (tuple, list)):
        raise PlanHeaderNotFound('단일 셀 또는 빈 시트: 생산계획 헤더 없음')
    probe = rows[:50]
    for i, row in enumerate(probe):
        if not isinstance(row, (tuple, list)):
            continue
        names = [header_name(v) for v in row]
        keys = [j for j, h in enumerate(names) if h == 'PMS']
        label = 'PMS'
        if not keys:
            keys = [j for j, h in enumerate(names)
                    if h in ('MODELSUFFIX', '모델서픽스', '모델SUFFIX')]
            label = 'Model.Suffix'
        if not keys:
            continue
        date_header = None
        for k in (i, i-1, i+1, i-2, i+2):
            if 0 <= k < len(probe) and isinstance(probe[k], (tuple, list)):
                days = [header_day(v, date(2000, 1, 1)) for v in probe[k]]
                # A daily sequence prevents Due Date/PST values on data rows
                # from being mistaken for a separate date header.
                if any(a and b and abs(b-a) == timedelta(days=1)
                       for a, b in zip(days, days[1:])):
                    date_header = k
                    break
        if date_header is None:
            continue
        if len(keys) != 1:
            raise ValueError(f'생산계획 {i+1}행: {label} 헤더가 여러 개입니다. 사용할 열 확인 필요')
        def optional(aliases):
            found = [j for j, h in enumerate(names) if h in aliases]
            if len(found) > 1:
                raise ValueError(f'생산계획 {i+1}행: 보조 헤더 중복 {aliases}')
            return found[0] if found else None
        return {'name':f'{col(keys[0]+1)}열 {label}', 'header':i, 'key':keys[0],
                'line':optional(('LINE', '라인', '생산라인')),
                'demand':optional(('DEMANDID', '작업번호', '작업지시번호')),
                'date_header':date_header, 'date_start':0,
                'data_start':max(i, date_header)+1}
    raise PlanHeaderNotFound('상단 50행에서 PMS/Model.Suffix/모델서픽스 및 날짜 헤더를 찾지 못했습니다.')

def choose_plan_sheet(candidates):
    """주 계획 시트를 우선하여 보조/필터 시트의 중복 집계를 피합니다."""
    if not candidates:raise ValueError('생산계획 시트를 찾지 못했습니다. PMS/Model.Suffix/모델서픽스와 날짜 헤더를 확인하세요.')
    for preferred in ('PRODUCTION_PLAN_R+F','계획'):
        found=[(name,layout) for name,layout in candidates if norm(name)==preferred]
        if len(found)==1:return found[0]
    if len(candidates)==1:return candidates[0]
    raise ValueError('생산계획 후보 시트가 여러 개입니다: '+', '.join(name for name,_ in candidates))

def template_blocks(rows):
    blocks=[]
    for i,row in enumerate(rows,1):
        if len(row)<3 or str(row[2] or '').strip()!='계획수량':continue
        part=norm(row[0])
        if not part:raise ValueError(f'PSI {i}행: A열 품번이 없습니다.')
        if i<2 or i+5>len(rows) or str(rows[i+4][2] or '').strip()!='과부족':
            raise ValueError(f'PSI {part}: 과부족 행 위치를 확인하세요.')
        blocks.append((part,i))
    if not blocks:raise ValueError('PSI 양식에서 계획수량 구간을 찾지 못했습니다.')
    return blocks

def prepare(plan, bom, s7, base, blocks):
    blocks=list(blocks)
    if not blocks:raise ValueError('PSI 품번 구간이 없습니다.')
    parts=tuple(dict.fromkeys(p for p,_ in blocks))
    layout=plan_layout(plan)
    if len(bom)<2 or norm(bom[0][4])!='PART_NO':
        raise ValueError('BOM_LIST E열 PART_NO 헤더를 확인하세요.')
    if not s7 or norm(s7[0][4])!='P/NO':
        raise ValueError('S7 E열 P/NO 헤더를 확인하세요.')
    dates=[base+timedelta(days=i) for i in range(15)]
    mapping=defaultdict(set)
    for idx,r in enumerate(bom[1:],2):
        key,part=norm(r[3]),norm(r[4])
        if not key or key=='.' or not part: continue
        mapping[key].add(part)
    absent=set(parts)-{part for matched_parts in mapping.values() for part in matched_parts}
    datecols={}
    for j,h in enumerate(plan[layout['date_header']]):
        if j<layout['date_start']: continue
        d=header_day(h,base)
        if d in dates:
            if d in datecols: raise ValueError(f'생산계획 날짜 열 중복: {d}')
            datecols[d]=j
    missing=set(dates)-set(datecols)
    if missing: raise ValueError('계획서에 필요한 날짜 열 없음: '+', '.join(map(str,sorted(missing))))
    stocks={}
    inventory={}
    missing_stock_parts=[]
    for p in parts:
        rows=[r for r in s7[1:] if norm(r[4])==p]
        if not rows:
            stocks[p]=None
            inventory[p]={'W합계':None,'첫X재고':None}
            missing_stock_parts.append(p)
            continue
        w=[]
        for r in rows:
            v=r[22]
            if v in (None,''): v=0
            if not number(v): raise ValueError(f'{p} W열 재고가 숫자가 아닙니다.')
            w.append(v)
        x=rows[0][23]
        if x in (None,''): x=0
        if not number(x): raise ValueError(f'{p} 첫 X열 재고가 숫자가 아닙니다.')
        inventory[p]={'W합계':sum(w),'첫X재고':x}
        stocks[p]=sum(w)+x
    raw=[]; totals={p:([None]*15 if p in absent else [0]*15) for p in parts}
    counts={p:0 for p in parts}
    ignored=defaultdict(int); annotations=[]
    for idx,r in enumerate(plan[layout['data_start']:],layout['data_start']+1):
        key=norm(r[layout['key']]) if len(r)>layout['key'] else ''
        targets=[p for p in parts if p in mapping.get(key,set())]
        if not targets:
            if key: ignored[key]+=1
            continue
        values=[]
        for i,d in enumerate(dates):
            v=r[datecols[d]] if datecols[d]<len(r) else None
            if v in (None,''): v=0
            if isinstance(v,str):
                try: v=float(v.replace(',','').strip())
                except ValueError:
                    if v.startswith('#'): raise ValueError(f'계획 {idx}행 {d}: 오류 셀 {v}')
                    annotations.append({'행':idx,'날짜':d.isoformat(),'메모':v})
                    v=0
            if not number(v) or v<0: raise ValueError(f'계획 {idx}행 {d}: 생산수량 오류 {v!r}')
            values.append(v)
        # 원본 B 품번, C PMS, D 작업번호, E 원본행, Q 부품 시작재고, T:AH 생산대수.
        for p in targets:
            for i,v in enumerate(values):totals[p][i]+=v
            out=[None]*34
            def metadata(field):
                j=layout[field]
                return r[j] if j is not None and j<len(r) else None
            out[0]=metadata('line'); out[1]=p; out[2]=key; out[3]=metadata('demand'); out[4]=idx
            out[16]=stocks[p] if counts[p]==0 else 0
            out[19:34]=values
            raw.append(out); counts[p]+=1
    for p in parts:
        if counts[p]==0:
            out=[None]*34;out[1]=p;out[16]=stocks[p]
            raw.append(out)
    return {'base':base.isoformat(),'dates':[serial(d) for d in dates],
            'raw':raw,'totals':totals,'stocks':stocks,'inventory':inventory,
            'counts':dict(counts),'ignored':dict(ignored),'annotations':annotations,
            'missing_parts':sorted(absent),'missing_stock_parts':missing_stock_parts,
            'parts':parts,'blocks':blocks,'plan_format':layout['name']}

class MemoryBook:
    """PSI의 기존 전일 공급 반영 수식을 독립 계산하는 검증용 어댑터."""
    def __init__(self,data):
        self.data=data; self.cells={}
        self.blocks=data['blocks']
        self.row_parts={r:p for p,r in self.blocks}
        self.grid=[[None]*18 for _ in range(max(r for _,r in self.blocks)+6)]
        for p,r in self.blocks:
            self.grid[r-2][3:18]=data['dates']
            self.grid[r-1][0]=p; self.grid[r-1][2]='계획수량'
            for n,label in enumerate(('공급수량(중국선적)','공급수량(필리핀AIR)','공급수량(필리핀선적)','공급수량(사내조립)','과부족'),1):
                self.grid[r+n-1][2]=label
    def rows(self,name): return self.grid
    def clear_supply(self,name,row):
        for c in range(4,19): self.cells.pop((row,c),None)
    def write_supply(self,name,row,c,qty,color): self.cells[row,c]=(qty,color)
    def calculate(self): pass
    def balances(self,name,row):
        r=row-5;p=self.row_parts[r]
        if p in self.data.get('missing_parts',[]) or p in self.data.get('missing_stock_parts',[]):return [None]*15
        balance=self.data['stocks'][p]; out=[]
        for i,q in enumerate(self.data['totals'][p]):
            if i: balance+=sum(self.cells.get((rr,i+3),(0,''))[0] for rr in range(r+1,r+5))
            balance=round_excel(balance-round_excel(q/2));out.append(balance)
        return out
    def value(self,name,r,c):return self.cells.get((r,c),(None,''))[0]
