import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import MagicMock, patch
from types import SimpleNamespace
from datetime import date
import queue

sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from xf_app import resolve_bundled_paths, validate_input_files, App, run


class PathTests(unittest.TestCase):
    def setUp(self):
        self.temp=TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.base=Path(self.temp.name)
        self.paths={}
        for key,name in [('plan','계획.xlsb'),('bom','BOM_LIST1.xlsx'),
                         ('s7','1021s7.xlsx'),('template','XF_식세기PSI_양식.xlsx')]:
            p=self.base/name;p.write_bytes(b'test')
            self.paths[key]=str(p)
        self.paths['output']=str(self.base/'결과')

    def test_moved_bundled_paths_are_repaired(self):
        paths=dict(self.paths)
        paths['bom']=r'C:\old\BOM_LIST1.xlsx'
        paths['template']=r'C:\old\XF_식세기PSI_양식.xlsx'
        resolved,repairs=resolve_bundled_paths(paths,self.base)
        self.assertEqual(resolved,self.paths)
        self.assertEqual(len(repairs),2)
        self.assertEqual(len(validate_input_files(resolved)),4)
        self.assertEqual(paths['bom'],r'C:\old\BOM_LIST1.xlsx')

    def test_existing_custom_files_and_missing_custom_files_are_preserved(self):
        for name in ('custom_BOM.xlsx','custom_PSI.xlsx'):
            p=self.base/name;p.write_bytes(b'custom')
        for exists in (True,False):
            paths=dict(self.paths)
            paths['bom']=str(self.base/'custom_BOM.xlsx')
            paths['template']=str(self.base/'custom_PSI.xlsx')
            if not exists:
                Path(paths['bom']).unlink();Path(paths['template']).unlink()
            self.assertEqual(resolve_bundled_paths(paths,self.base),(paths,[]))

    def test_missing_inputs_identify_labels_and_paths(self):
        paths=dict(self.paths)
        paths['plan']=str(self.base/'missing.xlsb');paths['s7']=''
        with self.assertRaises(ValueError) as ctx:validate_input_files(paths)
        msg=str(ctx.exception)
        self.assertIn('생산계획서: '+paths['plan'],msg)
        self.assertIn('S7 입고일정: 파일 미선택',msg)
        self.assertNotIn('같은 파일',msg)

    def test_duplicate_inputs_have_distinct_message(self):
        paths=dict(self.paths);paths['s7']=paths['plan']
        with self.assertRaises(ValueError) as ctx:validate_input_files(paths)
        self.assertIn('생산계획서 / S7 입고일정',str(ctx.exception))

    def test_gui_shows_full_missing_file_error_without_starting_worker(self):
        paths=dict(self.paths);paths['plan']=str(self.base/'missing.xlsb')
        app=SimpleNamespace(day=MagicMock(),values={k:MagicMock() for k in paths},events=queue.Queue())
        app.day.get.return_value='2026-10-21'
        for k,v in paths.items():app.values[k].get.return_value=v
        with patch('xf_app.messagebox.showerror') as show, patch('xf_app.threading.Thread') as thread, patch('xf_app.save_settings'):
            App.start_run(app)
            thread.assert_not_called()
            # Show the full message rather than just the final instruction.
            self.assertIn(paths['plan'],show.call_args.args[1])
            self.assertIn('[찾기]',show.call_args.args[1])

    def test_run_validates_paths_before_excel_import(self):
        paths=dict(self.paths);paths['s7']=str(self.base/'missing_s7.xlsx')
        with self.assertRaisesRegex(ValueError,'S7 입고일정'):
            run(paths,date(2026,10,21),lambda text:None)


if __name__=='__main__':unittest.main()
