"""PSI business rules, independent of Excel/Windows for repeatable testing."""
from dataclasses import dataclass
from datetime import date, datetime, timedelta
import math
import re

GREEN = '92D050'
BLUE = '5B9BD5'
ORANGE = 'F4B183'
SHEETS = ('F1',)


def number(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value)


def as_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if number(value) and 36526 <= value <= 73415:
        return date(1899, 12, 30) + timedelta(days=int(value))
    return None


def category(label):
    if re.match(r'^조\d+-\d+', label):
        return 'assembly'
    if label.startswith(('필에', '베에')):
        return 'air'
    if label.startswith('서') and not label.startswith('서브'):
        return 'china'
    if label.startswith(('필', '베')):
        return 'sea'
    return 'unknown'


def color(record):
    if record.kind == 'assembly':
        return ORANGE
    return BLUE if record.label.endswith('@@') else GREEN


def previous_workday(day):
    day -= timedelta(days=1)
    while day.weekday() >= 5:
        day -= timedelta(days=1)
    return day


@dataclass
class Record:
    row: int
    part: str
    qty: float
    label: str
    day: object
    kind: str


def source_records(rows):
    """Full A:K source rows, including header. Nonempty invalid I is reported."""
    records = {}
    for rownum, row in enumerate(rows[1:], 2):
        part = str(row[4] or '').strip().upper()
        qty, label, day = row[8], str(row[9] or '').strip(), row[10]
        if not part or qty in (None, '', 0):
            continue
        record = Record(rownum, part, qty, label, day, category(label))
        records.setdefault(part, []).append(record)
    return records


def process(book, records, run_day, progress=lambda text: None):
    """Adapter owns reads, Excel calculation, writes and formatting only.

    Same-part duplicate PSI blocks are processed individually and reported.
    Mixed confirmed/requested shipments sharing one cell are blue and reported.
    """
    blocks, issues, writes = [], [], []
    totals, colors = {}, {}

    def issue(b, r, reason):
        issues.append({'시트': b['sheet'], '품번': b['part'],
                       '원본행': r.row if r else '', '수량': r.qty if r else '',
                       '구분': r.label if r else '', '입고일': r.day if r else '', '사유': reason})

    # Validate all blocks before clearing anything.
    for sheet in SHEETS:
        rows = book.rows(sheet)
        for rownum, row in enumerate(rows, 1):
            if str(row[2] or '').strip() != '계획수량':
                continue
            part = str(row[0] or '').strip().upper()
            if rownum < 2 or rownum + 5 > len(rows) or rows[rownum + 4][2] != '과부족':
                raise ValueError(f'{sheet} {part}: 과부족 행 위치가 기존 양식과 다릅니다.')
            header = rows[rownum - 2]
            if as_date(header[3]) != run_day:
                raise ValueError(f'{sheet} {part}: PSI 시작 날짜가 {run_day}와 다릅니다. 당일 PSI를 선택해주세요.')
            supply = {r: str(rows[r - 1][2]) for r in range(rownum + 1, rownum + 5)
                      if str(rows[r - 1][2] or '').startswith('공급수량')}
            if not supply:
                raise ValueError(f'{sheet} {part}: 공급수량 행을 찾지 못했습니다.')
            dates = {c: as_date(header[c - 1]) for c in range(4, 19) if as_date(header[c - 1])}
            b = dict(sheet=sheet, part=part, plan=rownum, balance=rownum+5, supply=supply, dates=dates)
            blocks.append(b)
            if len(dates) != 15:
                issue(b, None, 'PSI 날짜에 오류/빈칸 있음. 유효한 날짜만 처리')
    if not blocks:
        raise ValueError('PSI 품번 구간을 찾지 못했습니다.')
    for b in blocks:
        for r in b['supply']:
            book.clear_supply(b['sheet'], r)

    def add(b, rec, r, c):
        key = b['sheet'], r, c
        old_color, new_color = colors.get(key), color(rec)
        if old_color and old_color != new_color:
            issue(b, rec, '같은 칸에 @@ 물량과 일반 물량이 합산됨. 파란색 우선 표시')
        chosen = BLUE if BLUE in (old_color, new_color) else new_color
        totals[key] = totals.get(key, 0) + rec.qty
        colors[key] = chosen
        book.write_supply(*key, totals[key], chosen)
        writes.append({'시트': b['sheet'], '품번': b['part'], '원본행': rec.row,
                       '구분': rec.label, '날짜': b['dates'][c].isoformat(), '수량': rec.qty,
                       '셀': f'{chr(64+c)}{r}'})

    progress('선적·AIR 수량을 입력하고 있습니다.')
    for b in blocks:
        for rec in records.get(b['part'], []):
            if not number(rec.qty) or rec.qty < 0:
                issue(b, rec, '수량이 숫자가 아니거나 음수'); continue
            if rec.kind == 'assembly':
                continue
            if rec.kind == 'unknown':
                issue(b, rec, '공급 구분 규칙 미정'); continue
            if not number(rec.day) or not 1 <= rec.day <= 31 or int(rec.day) != rec.day:
                issue(b, rec, '입고일 미정 또는 형식 불일치'); continue
            cols = [c for c, d in b['dates'].items() if d.day == rec.day]
            if len(cols) != 1:
                issue(b, rec, '입고일이 PSI 표시기간 밖이거나 날짜가 중복됨'); continue
            if rec.kind == 'china':
                dest = [r for r, label in b['supply'].items() if '중국선적' in label]
            elif rec.kind == 'air':
                dest = [r for r, label in b['supply'].items() if 'AIR' in label.upper() or '에어' in label]
            else:
                dest = [r for r, label in b['supply'].items() if '베트남선적' in label or '필리핀선적' in label]
                if len(dest) > 1:
                    country = '베트남' if rec.label.startswith('베') else '필리핀'
                    dest = [r for r in dest if country in b['supply'][r]]
            if len(dest) != 1:
                issue(b, rec, '대응하는 공급수량 행 확인 필요'); continue
            add(b, rec, dest[0], cols[0])

    book.calculate()
    progress('과부족을 계산하여 사내조립 일정을 배치하고 있습니다.')
    for b in blocks:
        last_assembly_col = None
        for rec in records.get(b['part'], []):
            if rec.kind != 'assembly' or not number(rec.qty) or rec.qty < 0:
                continue
            dest = [r for r, label in b['supply'].items() if '사내조립' in label]
            if len(dest) != 1:
                issue(b, rec, '사내조립 행 없음. CKD 등은 기존 값 유지'); continue
            balances = book.balances(b['sheet'], b['balance'])
            shortage, error = None, False
            for c, dt in sorted(b['dates'].items()):
                val = balances[c-4]
                if not number(val) or abs(val) > 1e9:
                    error = True; break
                if val < 0:
                    shortage = dt; break
            if error:
                issue(b, rec, '과부족 계산 오류/누락으로 배치 불가'); continue
            if shortage is None:
                # The shortage determines timing, not how much of the S7
                # assembly stock exists. Retain remaining source records once
                # an assembly date has been established for this block.
                if last_assembly_col is None:
                    issue(b, rec, 'PSI 기간 내 부족 없음. 사내조립 배치일 확인 필요'); continue
                add(b, rec, dest[0], last_assembly_col)
                book.calculate()
                continue
            target = previous_workday(shortage)
            cols = [c for c, dt in b['dates'].items() if dt == target]
            if len(cols) != 1:
                issue(b, rec, '부족 전 영업일이 PSI 표시기간 밖'); continue
            add(b, rec, dest[0], cols[0])
            last_assembly_col = cols[0]
            book.calculate()
    for b in blocks:
        if sum(x['part'] == b['part'] for x in blocks) > 1:
            issue(b, None, '동일 품번이 여러 구간에 있어 각 구간에 같은 규칙 적용. 중복 집계 확인')
    book.calculate()
    for (sheet, r, c), expected in totals.items():
        actual = book.value(sheet, r, c)
        if not number(actual) or abs(actual-expected) > 1e-7:
            raise ValueError(f'{sheet} {chr(64+c)}{r}: 수량 검증 실패')
    counts = {code: sum(value == code for value in colors.values()) for code in (GREEN, BLUE, ORANGE)}
    return writes, issues, counts
