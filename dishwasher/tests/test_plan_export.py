import sys
import unittest
from pathlib import Path
from unittest.mock import MagicMock

sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from xf_plan_export import plan_part_numbers, write_part_number_column, make_room_for_part_numbers


class PlanExportTests(unittest.TestCase):
    def plan(self,key=7):
        header=[None]*30
        header[key]='PMS' if key!=5 else 'Model.Suffix'
        header[12:27]=[f'10/{i}' for i in range(20,32)]+['11/1','11/2','11/3']
        rows=[header]
        for label in ('MODEL.A','MODEL.B','unknown',None):
            row=[None]*30;row[key]=label;rows.append(row)
        return rows

    def bom(self):
        return [[None,None,None,'PMS','PART_NO'],
                [None,None,None,'MODEL.A','PART02'],
                [None,None,None,'MODEL.A','PART01'],
                [None,None,None,'model.a','part01'],
                [None,None,None,'MODEL.B','OUTSIDE_PSI'],
                [None,None,None,'.','IGNORE']]

    def test_all_parts_deduplicated_and_unknowns_visible_at_original_rows(self):
        plan=self.plan();before=[r[:] for r in plan]
        data=plan_part_numbers(plan,self.bom())
        self.assertEqual(data['values'],(('PART01\nPART02',),('OUTSIDE_PSI',),(0,),('',)))
        self.assertIs(type(data['values'][2][0]),int)
        self.assertEqual(data['matched'],2)
        self.assertEqual(data['issues'][0]['행'],4)
        self.assertEqual(data['column'],9)
        self.assertEqual(plan,before)

    def test_insert_position_tracks_key_and_existing_column_is_reused(self):
        for key in (5,7,8):
            plan=self.plan(key)
            self.assertEqual(plan_part_numbers(plan,self.bom())['column'],key+2)
            plan[0][key+1]='P/N'
            self.assertTrue(plan_part_numbers(plan,self.bom())['reuse'])

    def test_native_column_insertion_and_bulk_values(self):
        data=plan_part_numbers(self.plan(),self.bom())
        sheet=MagicMock();sheet.ProtectContents=False
        sheet.Range.return_value.Value2=tuple(tuple(v or None for v in row) for row in data['values'])
        write_part_number_column(sheet,data)
        sheet.Columns.return_value.Insert.assert_called_once_with(Shift=-4161,CopyOrigin=0)
        self.assertEqual(sheet.Range.return_value.Value2,data['values'])
        sheet.Columns.return_value.Insert.reset_mock()
        data['reuse']=True
        write_part_number_column(sheet,data)
        sheet.Columns.return_value.Insert.assert_not_called()

    def test_protected_sheet_is_not_changed(self):
        sheet=MagicMock();sheet.ProtectContents=True
        with self.assertRaises(ValueError):write_part_number_column(sheet,plan_part_numbers(self.plan(),self.bom()))
        sheet.Columns.assert_not_called()

    def overflow_sheet(self, edge_count):
        sheet=MagicMock()
        sheet.Columns.Count=16384
        sheet.UsedRange.Column=1
        sheet.UsedRange.Columns.Count=16384
        columns={c:MagicMock() for c in (9,31,32,16384)}
        sheet.Columns.side_effect=columns.__getitem__
        sheet.Range.return_value.MergeCells=False
        sheet.Application.WorksheetFunction.CountA.side_effect=lambda c: (
            edge_count if c is columns[16384] else int(c is columns[31]))
        return sheet,columns

    def test_overflow_retries_after_clearing_only_blank_edge_formats(self):
        sheet,cols=self.overflow_sheet(0)
        cols[9].Insert.side_effect=[RuntimeError('셀을 워크시트 밖으로 이동할 수 없습니다'),None]
        data=plan_part_numbers(self.plan(),self.bom())
        self.assertEqual(make_room_for_part_numbers(sheet,data,lambda _:None),9)
        cols[16384].ClearFormats.assert_called_once()
        self.assertEqual(cols[9].Insert.call_count,2)

    def test_overflow_with_edge_data_uses_empty_column_without_clearing(self):
        sheet,cols=self.overflow_sheet(1)
        cols[9].Insert.side_effect=RuntimeError('Cannot push non-empty cells off the worksheet')
        data=plan_part_numbers(self.plan(),self.bom())
        self.assertEqual(make_room_for_part_numbers(sheet,data,lambda _:None),32)
        cols[16384].ClearFormats.assert_not_called()
        cols[9].Insert.assert_called_once()

    def test_fallback_column_is_reused_on_next_run(self):
        plan=self.plan()
        plan[0].append('P/N (BOM)')
        data=plan_part_numbers(plan,self.bom())
        self.assertEqual(data['column'],31)
        self.assertTrue(data['reuse'])

    def test_single_cell_excel_return_and_blank_values(self):
        for key in ('MODEL.B','unknown',None):
            rows=self.plan()[:2];rows[1][7]=key
            data=plan_part_numbers(rows,self.bom())
            sheet=MagicMock();sheet.ProtectContents=False
            # Mimic Excel's scalar Value2 for a single cell after assignment.
            body=MagicMock();value=data['values'][0][0]
            type(body).Value2=property(lambda self:None if value=='' else value,lambda self,v:None)
            sheet.Range.side_effect=[MagicMock(),body]
            write_part_number_column(sheet,data)


if __name__=='__main__':unittest.main()
