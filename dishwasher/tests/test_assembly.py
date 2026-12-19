"""Run with: python -m unittest discover -s tests (from program)."""
import sys
import unittest
from pathlib import Path
from datetime import date, timedelta

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from rules import Record, process, ORANGE
from xf_core import MemoryBook, serial


class AssemblyTests(unittest.TestCase):
    def run_case(self, stock=534, plans=None, missing=False):
        part = 'EAD63647053'
        base = date(2026, 10, 20)
        if plans is None:
            plans = [226, 0, 175, 130, 236, 0, 75, 0, 205, 20, 0, 0, 0, 0, 183]
        data = {'blocks': [(part, 5)],
                'dates': [serial(base + timedelta(days=i)) for i in range(15)],
                'stocks': {part: stock}, 'totals': {part: [q * 2 for q in plans]},
                'missing_stock_parts': [part] if missing else []}
        records = [Record(i, part, q, label, None, 'assembly') for i, (q, label) in
                   enumerate([(100, '조10-13'), (100, '조10-14'),
                              (70, '조10-15'), (40, '조10-20')], 2)]
        records += [Record(8, part, 500, '필에@@', 23, 'air'),
                    Record(9, part, 490, '필86', 28, 'sea')]
        book = MemoryBook(data)
        writes, issues, _ = process(book, {part: records}, base)
        assembly = [w for w in writes if w['구분'].startswith('조')]
        return book, assembly, writes, issues

    def test_screenshot_keeps_all_four_assembly_records(self):
        book, assembly, writes, issues = self.run_case()
        self.assertEqual(sum(w['수량'] for w in assembly), 310)
        self.assertEqual([w['원본행'] for w in assembly], [2, 3, 4, 5])
        self.assertEqual({w['날짜'] for w in assembly}, {'2026-10-27'})
        self.assertEqual(book.cells[9, 11], (310, ORANGE))
        self.assertEqual([(w['날짜'], w['수량']) for w in writes[:2]],
                         [('2026-10-23', 500), ('2026-10-28', 490)])
        self.assertEqual(book.balances('F1', 10)[8:], [297, 767, 767, 767, 767, 767, 584])
        self.assertEqual(issues, [])

    def test_later_shortages_still_determine_later_dates(self):
        # First 100 covers 10/22; the next 100 covers 10/23. The remaining
        # 70+40 stay on that last established date after shortages disappear.
        _, assembly, _, issues = self.run_case(stock=0, plans=[0, 0, 50, 70] + [0] * 11)
        self.assertEqual([w['날짜'] for w in assembly],
                         ['2026-10-21', '2026-10-22', '2026-10-22', '2026-10-22'])
        self.assertEqual(sum(w['수량'] for w in assembly), 310)
        self.assertEqual(issues, [])

    def test_no_initial_shortage_requires_date_review(self):
        _, assembly, _, issues = self.run_case(stock=10000)
        self.assertEqual(assembly, [])
        self.assertEqual(sum(i['수량'] for i in issues), 310)
        self.assertTrue(all('배치일 확인 필요' in i['사유'] for i in issues))

    def test_unknown_stock_does_not_invent_schedule(self):
        _, assembly, _, issues = self.run_case(missing=True)
        self.assertEqual(assembly, [])
        self.assertEqual(sum(i['수량'] for i in issues), 310)
        self.assertTrue(all('계산 오류/누락' in i['사유'] for i in issues))


if __name__ == '__main__':
    unittest.main()
