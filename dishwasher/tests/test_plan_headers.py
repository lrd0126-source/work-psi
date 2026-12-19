import sys
import unittest
from pathlib import Path
from datetime import date, timedelta

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from xf_core import prepare, plan_layout, choose_plan_sheet, PlanHeaderNotFound, serial


class HeaderTests(unittest.TestCase):
    base = date(2026, 10, 20)

    def plan(self, key=7, label='PMS', header=2, date_start=12, separate=False):
        rows = [[None] * 70 for _ in range(header + 3)]
        rows[header][key] = label
        rows[header][0] = ' Line '
        rows[header][1] = 'Demand\nID'
        dh = header + int(separate)
        for i in range(15):
            rows[dh][date_start+i] = (self.base+timedelta(days=i)).strftime('%m/%d')
            rows[dh+1][date_start+i] = i*2+1
        rows[dh+1][key] = 'MODEL.ABC'
        rows[dh+1][0] = 'L1'
        rows[dh+1][1] = 'JOB01'
        return rows

    def prepare(self, rows):
        bom = [[None]*4+['PART_NO'], [None]*3+['MODEL.ABC', 'PART01']]
        s7 = [[None]*25, [None]*25]
        s7[0][4] = 'P/NO'
        s7[1][4] = 'PART01'
        s7[1][22:24] = [2, 3]
        return prepare(rows, bom, s7, self.base, [('PART01', 5)])

    def test_positions_and_header_variations(self):
        for key, label, h, ds in [(7,'PMS',2,12), (8,'p m s',2,23),
                                  (5,'Model.Suffix',1,9), (27,'Model / Suffix',30,40),
                                  (4,'모델서픽스',5,12), (9,'Model_Suffix',2,30)]:
            with self.subTest(key=key, label=label):
                rows = self.plan(key,label,h,ds)
                self.assertEqual(plan_layout(rows)['key'],key)
                data = self.prepare(rows)
                self.assertEqual(data['totals']['PART01'],[i*2+1 for i in range(15)])
                self.assertEqual(data['raw'][0][:4],['L1','PART01','MODEL.ABC','JOB01'])

    def test_separate_date_header(self):
        data = self.prepare(self.plan(separate=True))
        self.assertEqual(data['totals']['PART01'],[i*2+1 for i in range(15)])

    def test_typed_dates_and_optional_metadata(self):
        rows = self.plan()
        rows[2][0:2] = [None,None]
        for i in range(15):
            d=self.base+timedelta(days=i)
            rows[2][12+i] = d if i%2 else serial(d)
        self.assertEqual(self.prepare(rows)['raw'][0][:4],[None,'PART01','MODEL.ABC',None])

    def test_missing_or_duplicate_date_fails(self):
        for value in (None,'10/20'):
            rows=self.plan();rows[2][26]=value
            with self.assertRaises(ValueError):self.prepare(rows)

    def test_duplicate_key_is_not_silently_selected(self):
        rows=self.plan();rows[2][8]='PMS'
        with self.assertRaises(ValueError):plan_layout(rows)

    def test_unrelated_sheet_is_ignored_and_primary_is_selected(self):
        rows=self.plan(); rows[2][12:27]=[None]*15
        rows[3][12:14]=[serial(self.base),serial(self.base)]
        with self.assertRaises(PlanHeaderNotFound):plan_layout(rows)
        layout=plan_layout(self.plan())
        self.assertEqual(choose_plan_sheet([('실적',layout),('계획_Raw',layout),('계획',layout)])[0],'계획')
        with self.assertRaises(ValueError):choose_plan_sheet([('A',layout),('B',layout)])

    def test_single_cell_excel_values_are_not_header_tables(self):
        # Excel COM Value2 is a scalar for a single cell, including None
        # for blank separator sheets such as Raw▶ and 피벗▶.
        for value in (None, '', 'Raw▶', 'PMS', 0, 46315, True, (), ((None,),)):
            with self.subTest(value=value):
                with self.assertRaises(PlanHeaderNotFound):plan_layout(value)

    def test_workbook_scan_continues_past_scalar_separator_sheets(self):
        from unittest.mock import MagicMock
        from types import SimpleNamespace as NS
        from xf_app import read_plan_book
        rows = tuple(tuple(row) for row in self.plan())
        sheets = []
        for name, value in [('Raw▶',None), ('피벗▶','구분'), ('계획',rows)]:
            sheet=MagicMock()
            sheet.Name=name
            nr,nc=(len(rows),len(rows[0])) if name=='계획' else (1,1)
            sheet.UsedRange=NS(Row=1,Column=1,Rows=NS(Count=nr),Columns=NS(Count=nc))
            sheet.Rows.Count=1048576
            sheet.Columns.Count=16384
            sheet.Range.return_value.Value2=value
            sheet.Cells.return_value.End.return_value=NS(Row=nr,Column=nc)
            sheets.append(sheet)
        worksheets=MagicMock()
        worksheets.Count=len(sheets)
        worksheets.side_effect=lambda key: sheets[key-1] if isinstance(key,int) else next(s for s in sheets if s.Name==key)
        book=NS(Worksheets=worksheets)
        logs=[]
        actual,name=read_plan_book(book,logs.append)
        self.assertEqual(name,'계획')
        self.assertEqual(actual,rows)
        self.assertIn('H열 PMS',logs[0])


if __name__ == '__main__':
    unittest.main()
