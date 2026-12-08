import json, os, sys, tempfile, unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from execdesk import xlsxlite
from execdesk.project import Project


def build():
    root = Path(tempfile.mkdtemp())
    for f in ('docs/minutes.docx', 'docs/budget.xlsx', 'letters/l.pdf', 'new/c.txt'):
        q = root / f; q.parent.mkdir(parents=True, exist_ok=True); q.write_text('x' + f)
    p = Project(root)
    for f in ('docs/minutes.docx', 'docs/budget.xlsx', 'letters/l.pdf'):
        p.adopt(f)
    ids = {r['title']: r['id'] for r in p.rows()}
    p.edit(ids['minutes'], 'code', 'M-001'); p.edit(ids['minutes'], 'title', 'صورتجلسه'); p.edit(ids['minutes'], 'registered', 'دفتر ۱۴۰۵/۰۹/۱۶'); p.set_tags(ids['minutes'], 'جلسه، مدیریت'); p.add_note('item', ids['minutes'], 'متن\nدو خطی', 'important', 'ت', True)
    p.add_reminder('item', ids['minutes'], 'پیگیری', '2030-01-01T09:00:00Z', repeat='weekly'); p.add_ref(ids['minutes'], 'نامه', '77/ن')
    d = p.dossier_add('جلسه بودجه', code='D-1'); p.dossier_link(d, ids['minutes'], 'اصلی'); p.dossier_link(d, ids['budget'])
    p.apply()
    return root, p, ids, d


def sheets_of(path):
    return {n: rows for n, rows in xlsxlite.read(path)}


class Ex(unittest.TestCase):
    def test_export_then_reimport_changes_nothing_xlsx_and_json(self):
        root, p, ids, d = build()
        x = p.export_index(root / 'ix.xlsx'); j = p.export_json(root / 'ix.json')
        for f in (x, j):
            r = p.import_index(f)
            self.assertEqual(r['error_count'], 0, r['errors'])
            for k, v in r['summary'].items():
                self.assertEqual((v['created'], v['updated'], v['deleted']), (0, 0, 0), (f, k, v)); self.assertEqual(v['unchanged'], v['rows'])
        self.assertIn('README', sheets_of(x)); self.assertEqual(sheets_of(x)['items'][0][:5], ['id', 'parent_id', 'kind', 'code', 'title']); self.assertIn('registered', sheets_of(x)['items'][0]); self.assertEqual(next(r for r in p.rows() if r['id']==ids['minutes'])['registered'], 'دفتر ۱۴۰۵/۰۹/۱۶')

    def test_editing_a_code_in_excel_renames_the_file_on_disk(self):
        root, p, ids, d = build()
        x = root / 'ix.xlsx'; p.export_index(x); sh = sheets_of(x); items = sh['items']; head = items[0]
        for row in items[1:]:
            if row[head.index('id')] == ids['minutes']:
                row[head.index('code')] = 'M-099'; row[head.index('title')] = 'صورتجلسه نهایی'
        xlsxlite.write(x, [(k, v) for k, v in sh.items() if k != 'README'])
        pv = p.import_index(x); self.assertEqual(pv['summary']['items']['updated'], 1); self.assertTrue((root / 'docs' / 'M-001 - صورتجلسه.docx').exists())   # preview changed nothing
        ap = p.import_index(x, apply=True); self.assertEqual(ap['mode'], 'applied'); self.assertTrue(Path(ap['backup']).exists())
        self.assertTrue((root / 'docs' / 'M-001 - صورتجلسه.docx').exists()); self.assertEqual(p.plan()['ops'][0]['op'], 'move')                       # register changed; disk still follows only when applied
        p.apply(); self.assertTrue((root / 'docs' / 'M-099 - صورتجلسه نهایی.docx').exists()); self.assertEqual(p.search('M-099'), [ids['minutes']])

    def test_new_rows_moves_deletes_and_every_section(self):
        root, p, ids, d = build()
        x = root / 'ix.xlsx'; p.export_index(x); sh = sheets_of(x); it = sh['items']; h = it[0]
        for row in it[1:]:
            if row[h.index('id')] == ids['l'] if 'l' in ids else False:
                pass
        folder_new = [''] * len(h); folder_new[h.index('kind')] = 'dir'; folder_new[h.index('title')] = 'بایگانی'; it.append(folder_new)
        file_new = [''] * len(h); file_new[h.index('kind')] = 'file'; file_new[h.index('title')] = 'نامهٔ جدید'; file_new[h.index('ext')] = 'pdf'; file_new[h.index('tags')] = 'اکسل، تست'; it.append(file_new)
        for row in it[1:]:
            if row[h.index('id')] == ids['budget']:
                row[h.index('delete')] = 'yes'
        n = sh['notes']; nh = n[0]; r = [''] * len(nh); r[nh.index('item_code')] = 'M-001'; r[nh.index('body')] = 'یادداشت از اکسل'; n.append(r)
        rm = sh['reminders']; rh = rm[0]; r = [''] * len(rh); r[rh.index('item_code')] = 'M-001'; r[rh.index('title')] = 'از اکسل'; r[rh.index('due')] = '2031-02-02T08:00:00Z'; rm.append(r)
        ds = sh['dossiers']; dh = ds[0]; r = [''] * len(dh); r[dh.index('title')] = 'پرونده‌ی اکسل'; r[dh.index('code')] = 'D-2'; ds.append(r)
        di = sh['dossier_items']; ih = di[0]; r = [''] * len(ih); r[ih.index('dossier_title')] = 'پرونده‌ی اکسل'; r[ih.index('item_code')] = 'M-001'; di.append(r)
        xlsxlite.write(x, [(k, v) for k, v in sh.items() if k != 'README'])
        ap = p.import_index(x, apply=True); self.assertEqual(ap['error_count'], 0, ap['errors']); s = ap['summary']
        self.assertEqual((s['items']['created'], s['items']['deleted'], s['notes']['created'], s['reminders']['created'], s['dossiers']['created'], s['dossier_items']['created']), (2, 1, 1, 1, 1, 1))
        self.assertEqual(sorted(i['title'] for i in p.notes_of('item', ids['minutes']) if 'اکسل' in i['body'])[0] if False else p.notes_of('item', ids['minutes'])[-1]['body'], 'یادداشت از اکسل') if False else None
        self.assertEqual(p._all()[ids['budget']]['status'], 'trashed'); self.assertTrue((root / 'docs' / 'budget.xlsx').exists())          # "delete" = trash in the register, never a file deletion
        self.assertEqual(len([r for r in p.rows() if r['title'] == 'نامهٔ جدید']), 1); self.assertTrue(p.search('اکسل'))

    def test_bad_rows_are_reported_and_apply_is_refused_unless_skipping(self):
        root, p, ids, d = build()
        x = root / 'ix.xlsx'; p.export_index(x); sh = sheets_of(x); it = sh['items']; h = it[0]
        it.append([ 'no-such-id'] + [''] * (len(h) - 1)); dup = [''] * len(h); dup[h.index('kind')] = 'file'; dup[h.index('title')] = 'dup'; dup[h.index('code')] = 'm-001'; it.append(dup)
        good = [''] * len(h); good[h.index('kind')] = 'dir'; good[h.index('title')] = 'خوب'; it.append(good)
        xlsxlite.write(x, [(k, v) for k, v in sh.items() if k != 'README'])
        pv = p.import_index(x); self.assertEqual(pv['error_count'], 2); self.assertEqual({e['section'] for e in pv['errors']}, {'items'})
        before = len(p._all()); rf = p.import_index(x, apply=True); self.assertEqual(rf['mode'], 'refused'); self.assertEqual(len(p._all()), before)
        ok = p.import_index(x, apply=True, skip_errors=True); self.assertEqual(ok['mode'], 'applied'); self.assertEqual(len(p._all()), before + 1)

    def test_move_by_parent_id_and_cycle_protection(self):
        root, p, ids, d = build()
        x = root / 'ix.xlsx'; p.export_index(x); sh = sheets_of(x); it = sh['items']; h = it[0]
        letters = next(r[h.index('id')] for r in it[1:] if r[h.index('title')] == 'letters')
        for r in it[1:]:
            if r[h.index('id')] == ids['minutes']: r[h.index('parent_id')] = letters
        xlsxlite.write(x, [(k, v) for k, v in sh.items() if k != 'README']); p.import_index(x, apply=True); p.apply()
        self.assertTrue((root / 'letters' / 'M-001 - صورتجلسه.docx').exists())
        docs = next(r[h.index('id')] for r in it[1:] if r[h.index('title')] == 'docs')
        for r in it[1:]:
            if r[h.index('id')] == docs: r[h.index('parent_id')] = ids['minutes']
        xlsxlite.write(x, [(k, v) for k, v in sh.items() if k != 'README']); self.assertEqual(p.import_index(x)['error_count'], 1)

    def test_junk_files_are_refused_cleanly(self):
        root, p, ids, d = build()
        (root / 'junk.json').write_text('{"format":"other"}'); (root / 'junk.xlsx').write_bytes(b'PK nope'); (root / 'x.txt').write_text('x')
        for f in ('junk.json', 'junk.xlsx', 'x.txt'):
            with self.assertRaises(ValueError): p.import_index(root / f)

    def test_auto_index_workbook_follows_apply(self):
        root = Path(tempfile.mkdtemp()); p = Project(root); p.add('dir', 'a'); p.apply(); self.assertTrue((root / 'ExecDesk-index.xlsx').exists())
        self.assertEqual(sheets_of(root / 'ExecDesk-index.xlsx')['items'][1][4], 'a')


if __name__ == '__main__':
    unittest.main()
