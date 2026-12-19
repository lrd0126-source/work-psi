import json
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from xf_settings import normalize_path, save_settings, load_settings


class SettingsTests(unittest.TestCase):
    def test_windows_separators_quotes_spaces_and_unc(self):
        for value in (r'C:\Users\sle\Desktop\생산 계획.xlsx',
                      'C:/Users/sle/Desktop/생산 계획.xlsx',
                      ' "C:\\Users\\sle/Desktop/생산 계획.xlsx" '):
            self.assertEqual(normalize_path(value,'.'),'C:/Users/sle/Desktop/생산 계획.xlsx')
        self.assertEqual(normalize_path(r'\\server\share\계획.xlsx','.'),'//server/share/계획.xlsx')
        self.assertEqual(normalize_path('', '.'),'')

    def test_settings_follow_updates_and_bundled_files_follow_program(self):
        with TemporaryDirectory() as temp:
            root=Path(temp);old=root/'v1';new=root/'v2';old.mkdir();new.mkdir()
            shared=root/'userdata'/'설정.json'
            paths={'plan':r'C:\계획\1022.xlsx','s7':'C:/계획/1022s7.xlsx',
                   'bom':str(old/'BOM_LIST1.xlsx'),'template':str(old/'XF_식세기PSI_양식.xlsx'),
                   'output':str(old/'결과')}
            save_settings(paths,old,shared)
            data=json.loads(shared.read_text(encoding='utf-8'))
            self.assertEqual(data['bom'],'BOM_LIST1.xlsx')
            loaded=load_settings(new,shared)
            self.assertEqual(loaded['plan'],'C:/계획/1022.xlsx')
            self.assertEqual(loaded['s7'],'C:/계획/1022s7.xlsx')
            self.assertEqual(loaded['bom'],(new/'BOM_LIST1.xlsx').as_posix())
            self.assertEqual(loaded['output'],(new/'결과').as_posix())

    def test_old_local_config_and_custom_locations_are_preserved(self):
        with TemporaryDirectory() as temp:
            base=Path(temp)
            data={'plan':r'C:\계획\P.xlsx','bom':'D:/자체BOM.xlsx','output':'D:/결과'}
            (base/'설정.json').write_text(json.dumps(data),encoding='utf-8')
            shared=base/'stable'/'설정.json'
            loaded=load_settings(base,shared)
            save_settings(loaded,base,shared)
            self.assertEqual(load_settings(base,shared)['bom'],'D:/자체BOM.xlsx')
            self.assertEqual(load_settings(base,shared)['output'],'D:/결과')

    def test_malformed_config_falls_back(self):
        with TemporaryDirectory() as temp:
            base=Path(temp);shared=base/'bad.json';shared.write_text('null')
            (base/'설정.json').write_text('{"plan":"C:/plan.xlsx"}')
            self.assertEqual(load_settings(base,shared)['plan'],'C:/plan.xlsx')


if __name__=='__main__':unittest.main()
