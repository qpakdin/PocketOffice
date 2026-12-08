import sys, tempfile, unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from execdesk import util
from execdesk.project import Project
util.LOCAL_OFFSET_MIN = 210


def mk():
    root = Path(tempfile.mkdtemp())
    for f in ('shelf/drawer/x.pdf', 'shelf/drawer/y.txt', 'misc/z.doc'):
        (root / f).parent.mkdir(parents=True, exist_ok=True); (root / f).write_text(f)
    p = Project(root); p.adopt_all()
    return root, p


def item(p, title):
    return next(r for r in p.rows() if r['title'] == title)


class B(unittest.TestCase):
    def test_tree_board_is_shelf_card_group(self):
        root, p = mk()
        b = {s['name']: s for s in p.board('tree')}
        self.assertIn('shelf', b)
        self.assertEqual([c['title'] for c in b['shelf']['cards']], ['drawer'])
        self.assertEqual(sorted(r['title'] for g in b['shelf']['cards'][0]['groups'] for r in g['rows']), ['x.pdf', 'y.txt'])

    def test_one_file_many_cards_by_tag_and_mark(self):
        root, p = mk(); x = item(p, 'x')['id']
        p.set_tags(x, 'مالی، فوری'); p.edit(x, 'mark', '✅')
        t = {c['title']: sum(len(g['rows']) for g in c['groups']) for c in p.board('tag')[0]['cards']}
        self.assertEqual((t['مالی'], t['فوری']), (1, 1))
        self.assertIn('✅', [c['title'] for c in p.board('mark')[0]['cards']])
        self.assertIn('x.pdf', Path(p.export_board_html('tag')).read_text(encoding='utf-8'))
        self.assertEqual([u for u in p.unregistered() if 'board' in u['path'].lower()], [])   # exported report is not "unregistered"

    def test_dossier_board_and_buckets_survive_move(self):
        root, p = mk(); x = item(p, 'x')['id']
        d = p.dossier_add('جلسه'); p.dossier_link(d, x, 'پیوست')
        p.edit(x, 'code', 'A-001'); p.apply()
        c = p.board('dossier')[0]['cards'][0]
        self.assertEqual(c['groups'][0]['rows'][0]['code'], 'A-001')

    def test_macro_tag_then_move_to_folder_is_applied_on_disk(self):
        root, p = mk()
        p.save_macro({'name': 'بایگانی فوری', 'params': [], 'where': [{'field': 'tags', 'op': 'contains', 'value': 'فوری'}],
                      'do': [{'action': 'move_to', 'parent': 'misc'}]})
        p.set_tags(item(p, 'x')['id'], 'فوری')
        pv = p.run_macro('بایگانی فوری', preview=True); self.assertEqual(pv['matched'], 1)
        self.assertTrue((root / 'shelf/drawer/x.pdf').exists())                       # preview changes nothing
        p.run_macro('بایگانی فوری')
        self.assertTrue((root / 'shelf/drawer/x.pdf').exists())                       # register only, managed mode is off
        p.apply(); self.assertTrue((root / 'misc/x.pdf').exists())

    def test_macro_param_substitution_and_builtin_queries(self):
        root, p = mk()
        p.save_macro({'name': 'برچسب بزن', 'where': [{'field': 'title', 'op': 'contains', 'value': '{q}'}], 'do': [{'action': 'tag', 'value': '{tag}'}]})
        r = p.run_macro('برچسب بزن', {'q': 'y', 'tag': 'تست'}); self.assertEqual(r['matched'], 1)
        self.assertEqual(p.tags_of(item(p, 'y')['id']), ['تست'])
        self.assertEqual(p.run_macro('بدون کد')['matched'], len(p.rows()))
        with self.assertRaises(ValueError): p.run_macro('نیست')

    def test_reports_all_kinds_render_html_and_xlsx(self):
        from execdesk import xlsxlite
        root, p = mk(); x = item(p, 'x')['id']
        d = p.dossier_add('جلسه'); p.dossier_link(d, x); p.add_note('item', x, 'یادداشت آزمون'); p.edit(x, 'code', 'A-001'); p.apply(); p.scan()
        for kind, prm in (('dossier', {'id': d}), ('archive', {}), ('timesheet', {'from': '2020-01-01', 'to': '2099-01-01'}), ('analysis', {}),
                          ('filter', {'where': [{'field': 'code', 'op': 'notempty'}], 'title': 'آزمون'})):
            rep = p.report(kind, prm)
            html = p.report_html(rep); self.assertIn(rep['title'], html)
            out = root / f'r-{kind}.xlsx'; p.report_xlsx(rep, out); self.assertTrue(xlsxlite.read(out))
        ts = p.report('timesheet', {'from': '2020-01-01', 'to': '2099-01-01'})
        self.assertTrue(any('A-001' in str(r) for s in ts['sections'] for r in s.get('rows', [])))   # the move and the edit are in the activity log
        with self.assertRaises(ValueError): p.report('nope')
        bx = p.export_board_xlsx('tree'); self.assertTrue(xlsxlite.read(bx))
        self.assertEqual([u for u in p.unregistered() if u['path'].startswith('ExecDesk-board')], [])


if __name__ == '__main__':
    unittest.main()
