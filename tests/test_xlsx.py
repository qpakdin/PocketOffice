import sys, tempfile, unittest, zipfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from execdesk import xlsxlite


class X(unittest.TestCase):
    def test_round_trip_keeps_text_exactly(self):
        p = Path(tempfile.mkdtemp()) / 'a.xlsx'
        xlsxlite.write(p, [('files', [['id', 'code', 'title', 'note'], ['1', '007', 'صورتجلسه', 'a&b <c>\nخط دو'], ['2', '', 'x', '"q"']]), ('گزارش/۱', [['h'], ['v']])])
        s = dict(xlsxlite.read(p)); self.assertEqual(s['files'][1], ['1', '007', 'صورتجلسه', 'a&b <c>\nخط دو']); self.assertEqual(s['files'][2][1], ''); self.assertIn('گزارش_۱', s)

    def test_files_written_by_us_open_in_openpyxl_and_vice_versa(self):
        try:
            import openpyxl
        except ImportError:
            self.skipTest('openpyxl not installed (only needed for this cross-check)')
        d = Path(tempfile.mkdtemp()); p = d / 'ours.xlsx'
        xlsxlite.write(p, [('files', [['id', 'code'], ['1', '007'], ['2', 'A-1']], False), ('n', [['h', 'n'], ['a', '12'], ['b', '1.5']], True)])
        wb = openpyxl.load_workbook(p); self.assertEqual([c.value for c in wb['files'][2]], ['1', '007']); self.assertTrue(wb['files'].sheet_view.rightToLeft); self.assertEqual(wb['n']['B2'].value, 12)
        q = d / 'theirs.xlsx'; wb2 = openpyxl.Workbook(); ws = wb2.active; ws.title = 'items'; ws.append(['id', 'title', 'n']); ws.append(['r1', 'عنوان فارسی', 1405]); ws.append(['r2', None, 2.5]); wb2.save(q)
        r = dict(xlsxlite.read(q))['items']; self.assertEqual(r[1], ['r1', 'عنوان فارسی', '1405']); self.assertEqual(r[2], ['r2', '', '2.5'])

    def test_garbage_is_a_clean_error(self):
        p = Path(tempfile.mkdtemp()) / 'bad.xlsx'; p.write_bytes(b'not a zip')
        with self.assertRaises(ValueError): xlsxlite.read(p)
        z = Path(tempfile.mkdtemp()) / 'z.xlsx'
        with zipfile.ZipFile(z, 'w') as f: f.writestr('hello.txt', 'x')
        with self.assertRaises(ValueError): xlsxlite.read(z)


if __name__ == '__main__':
    unittest.main()
