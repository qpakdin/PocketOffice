import os, sys, tempfile, unittest, shutil
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from execdesk import util
from execdesk.project import Project


def mk(files=()):
    root = Path(tempfile.mkdtemp())
    for f in files:
        p = root / f
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text('x' + f)
    return root


class Engine(unittest.TestCase):
    def test_register_then_apply_creates_structure_on_disk(self):
        root = mk(); p = Project(root)
        a = p.add('dir', 'قرارداد', code='A-001'); b = p.add('dir', 'ضمیمه‌ها', parent=a); p.add('file', 'نامه', parent=b, ext='.pdf', code='A-002')
        pl = p.plan()
        self.assertEqual([o['op'] for o in pl['ops']], ['create', 'create'])
        self.assertFalse((root / 'A-001 - قرارداد').exists())                      # a plan changes nothing
        r = p.apply()
        self.assertEqual(r['done'], 2)                                              # two folders (the file has no disk file yet)
        self.assertTrue((root / 'A-001 - قرارداد' / 'ضمیمه‌ها').is_dir())

    def test_code_change_renames_and_children_follow(self):
        root = mk(['docs/old.pdf', 'docs/sub/deep.txt']); p = Project(root)
        d = p.add('dir', 'docs'); p.db.execute('update items set disk_rel=? where id=?', ('docs', d)); p.db.commit()
        f1 = p.add('file', 'old', parent=d, ext='.pdf'); p.db.execute('update items set disk_rel=? where id=?', ('docs/old.pdf', f1))
        s = p.add('dir', 'sub', parent=d); p.db.execute('update items set disk_rel=? where id=?', ('docs/sub', s))
        f2 = p.add('file', 'deep', parent=s, ext='.txt'); p.db.execute('update items set disk_rel=? where id=?', ('docs/sub/deep.txt', f2)); p.db.commit()
        p.edit(d, 'code', 'K-7'); self.assertEqual(p.state()['pending'], 4)          # the folder and the three items below it (their paths change with it)
        p.apply()
        self.assertTrue((root / 'K-7 - docs' / 'sub' / 'deep.txt').exists())
        self.assertEqual(p.db.execute('select disk_rel from items where id=?', (f2,)).fetchone()[0], 'K-7 - docs/sub/deep.txt')
        p.edit(f1, 'code', 'K-8'); p.apply()
        self.assertTrue((root / 'K-7 - docs' / 'K-8 - old.pdf').exists())

    def test_move_between_folders_changes_disk(self):
        root = mk(['in/a.txt']); p = Project(root)
        i = p.add('dir', 'in'); o = p.add('dir', 'out'); p.db.execute('update items set disk_rel=? where id=?', ('in', i)); p.db.commit()
        f = p.add('file', 'a', parent=i, ext='.txt'); p.db.execute('update items set disk_rel=? where id=?', ('in/a.txt', f)); p.db.commit()
        p.apply(); p.move(f, o); self.assertTrue((root / 'in' / 'a.txt').exists())      # observation mode: nothing moved yet
        p.apply(); self.assertTrue((root / 'out' / 'a.txt').exists()); self.assertFalse((root / 'in' / 'a.txt').exists())

    def test_managed_mode_applies_immediately(self):
        root = mk(); p = Project(root); p.set_managed(True)
        d = p.add('dir', 'x'); self.assertTrue((root / 'x').is_dir())
        p.edit(d, 'title', 'y'); self.assertTrue((root / 'y').is_dir() and not (root / 'x').exists())

    def test_swap_of_two_names_uses_the_stage_and_loses_nothing(self):
        root = mk(['A-001 - one.txt', 'A-002 - two.txt']); p = Project(root)
        a = p.add('file', 'one', ext='.txt', code='A-001'); b = p.add('file', 'two', ext='.txt', code='A-002')
        p.db.execute('update items set disk_rel=? where id=?', ('A-001 - one.txt', a)); p.db.execute('update items set disk_rel=? where id=?', ('A-002 - two.txt', b)); p.db.commit()
        self.assertEqual(p.state()['pending'], 0)
        p.edit(b, 'code', 'B-009'); p.edit(a, 'code', 'A-002'); p.edit(b, 'code', 'A-001')   # swap the two codes
        r = p.apply()
        self.assertEqual((root / 'A-002 - one.txt').read_text(), 'xA-001 - one.txt'); self.assertEqual((root / 'A-001 - two.txt').read_text(), 'xA-002 - two.txt')
        self.assertEqual(r['issues'], [])

    def test_never_overwrites_an_unregistered_file(self):
        root = mk(['B-001 - n.txt', 'orig.txt']); p = Project(root)
        f = p.add('file', 'orig', ext='.txt'); p.db.execute('update items set disk_rel=? where id=?', ('orig.txt', f)); p.db.commit()
        p.edit(f, 'code', 'B-001'); p.edit(f, 'title', 'n'); r = p.apply()
        self.assertEqual(r['done'], 0); self.assertTrue(any('وجود دارد' in x['msg'] for x in r['issues']))
        self.assertEqual((root / 'B-001 - n.txt').read_text(), 'xB-001 - n.txt'); self.assertTrue((root / 'orig.txt').exists())

    def test_undo_restores_names_and_paths(self):
        root = mk(['d/f.txt']); p = Project(root)
        d = p.add('dir', 'd'); p.db.execute('update items set disk_rel=? where id=?', ('d', d)); p.db.commit()
        f = p.add('file', 'f', parent=d, ext='.txt'); p.db.execute('update items set disk_rel=? where id=?', ('d/f.txt', f)); p.db.commit()
        p.edit(d, 'code', 'Z-1'); p.apply(); self.assertTrue((root / 'Z-1 - d' / 'f.txt').exists())
        self.assertEqual(p.undo()['undone'], 1)
        self.assertTrue((root / 'd' / 'f.txt').exists()); self.assertEqual(p.db.execute('select disk_rel from items where id=?', (f,)).fetchone()[0], 'd/f.txt')

    def test_undo_stops_instead_of_clobbering(self):
        root = mk(['f.txt']); p = Project(root)
        f = p.add('file', 'f', ext='.txt'); p.db.execute('update items set disk_rel=? where id=?', ('f.txt', f)); p.db.commit()
        p.edit(f, 'code', 'Q-1'); p.apply(); (root / 'f.txt').write_text('someone else')
        r = p.undo(); self.assertEqual(r['undone'], 0); self.assertIn('اشغال', r['stopped']); self.assertEqual((root / 'f.txt').read_text(), 'someone else')

    def test_trash_moves_into_project_trash_never_deletes_and_restore_returns(self):
        root = mk(['a.txt']); p = Project(root)
        f = p.add('file', 'a', ext='.txt'); p.db.execute('update items set disk_rel=? where id=?', ('a.txt', f)); p.db.commit()
        p.trash(f); p.apply(); self.assertFalse((root / 'a.txt').exists()); t = list((root / '_ExecDesk' / 'trash').iterdir()); self.assertEqual(len(t), 1); self.assertEqual(t[0].read_text(), 'xa.txt')
        p.restore(f); p.apply(); self.assertEqual((root / 'a.txt').read_text(), 'xa.txt')


    def test_confirmed_delete_moves_disk_object_to_recycle_adapter_and_purges_db(self):
        root = mk(['folder/a.txt']); p = Project(root)
        d = p.adopt('folder', recursive=True)
        child = next(x['id'] for x in p.rows() if x['title'] == 'a')
        p.add_note('item', child, 'should be purged')
        recycled = root.parent / (root.name + '-recycle')
        def fake_recycle(paths):
            import shutil
            recycled.mkdir(exist_ok=True)
            if isinstance(paths, (str, Path)): paths = [paths]
            for path in paths: shutil.move(str(path), str(recycled / Path(path).name))
        p._send_to_windows_recycle_bin = fake_recycle
        result = p.delete_permanently(d)
        self.assertEqual(result['deleted'], 2)
        self.assertFalse((root / 'folder').exists())
        self.assertFalse(p._all())
        self.assertEqual(p.db.execute("select count(*) from notes where entity='item'").fetchone()[0], 0)
        self.assertIn('delete', (p.meta / 'operation-log.jsonl').read_text(encoding='utf-8'))


    def test_permanent_delete_refuses_stale_path_instead_of_orphaning_moved_file(self):
        root = mk(['old.txt']); p = Project(root); i = p.adopt('old.txt')
        (root / 'old.txt').rename(root / 'new.txt')
        with self.assertRaisesRegex(ValueError, 'تب تغییرات'):
            p.delete_permanently(i)
        self.assertIn(i, p._all())
        self.assertTrue((root / 'new.txt').exists())

    def test_accept_external_delete_purges_missing_identity_only_after_disk_check(self):
        root = mk(['a.txt']); p = Project(root); i = p.adopt('a.txt')
        with self.assertRaises(ValueError): p.accept_external_delete(i)
        (root / 'a.txt').unlink()
        p.accept_external_delete(i)
        self.assertNotIn(i, p._all())


    def test_v3_database_upgrades_to_v7_with_replace_and_project_identity(self):
        root = mk(); p = Project(root)
        p.db.execute('alter table items drop column content_hash')
        p.db.execute('alter table items drop column disk_name')
        p.db.execute('pragma user_version=3'); p.db.commit(); p.db.close()
        p2 = Project(root)
        cols = {r[1] for r in p2.db.execute('pragma table_info(items)')}
        self.assertTrue({'content_hash', 'disk_name', 'registered'} <= cols)
        self.assertEqual(p2.db.execute('pragma user_version').fetchone()[0], 7)
        self.assertTrue(list((root / '_ExecDesk' / 'backups').glob('before-upgrade-*.db')))

    def test_names_are_made_safe_for_windows(self):
        root = mk(); p = Project(root); p.add('dir', 'CON'); p.add('dir', 'a:b?c.'); p.apply()
        self.assertEqual(sorted(x for x in os.listdir(root) if x not in ('_ExecDesk', 'ExecDesk-index.xlsx')), ['_CON', 'a_b_c'])

    def test_case_insensitive_filesystems(self):
        old = util.CASEFOLD; util.CASEFOLD = True
        try:
            root = mk(['abc.txt']); p = Project(root); f = p.add('file', 'abc', ext='.txt'); p.db.execute('update items set disk_rel=? where id=?', ('abc.txt', f)); p.db.commit()
            self.assertEqual(p.state()['pending'], 0)
            p.edit(f, 'title', 'ABC'); self.assertEqual(p.state()['pending'], 0)          # same file for Windows: nothing to do
            p.edit(f, 'code', 'x-1'); p.apply(); self.assertTrue((root / 'x-1 - ABC.txt').exists())
        finally:
            util.CASEFOLD = old

    def test_crash_between_journal_and_database_is_recovered(self):
        root = mk(['f.txt']); p = Project(root)
        f = p.add('file', 'f', ext='.txt'); p.db.execute('update items set disk_rel=? where id=?', ('f.txt', f)); p.db.commit()
        p.edit(f, 'code', 'R-1')
        # simulate: journal row written, file renamed, process died before the database learned it
        p.db.execute("insert into journal(batch,ts,item_id,op,src,dst,state) values('b','t',?,'move','f.txt','R-1 - f.txt','pending')", (f,)); p.db.commit()
        os.rename(root / 'f.txt', root / 'R-1 - f.txt'); p.db.close()
        q = Project(root); self.assertEqual(q.db.execute('select disk_rel from items where id=?', (f,)).fetchone()[0], 'R-1 - f.txt')
        self.assertEqual(q.db.execute("select state from journal where batch='b'").fetchone()[0], 'done')

    def test_edit_log_and_revert(self):
        root = mk(); p = Project(root); d = p.add('dir', 'x'); p.edit(d, 'title', 'y'); e = p.db.execute("select id from edits where field='title'").fetchone()[0]
        p.revert_edit(e); self.assertEqual(p.db.execute('select title from items where id=?', (d,)).fetchone()[0], 'x')

    def test_assign_codes_by_folder_prefix(self):
        root = mk(); p = Project(root); d = p.add('dir', 'نامه‌ها', prefix='N'); p.add('file', 'ب', parent=d, ext='.pdf'); p.add('file', 'الف', parent=d, ext='.pdf')
        self.assertEqual(sorted(r['code'] for r in p.rows() if r['kind'] == 'file'), ['N-001', 'N-002'])

    def test_invalid_edits_are_rejected(self):
        root = mk(); p = Project(root); a = p.add('dir', 'a', code='A-1'); b = p.add('dir', 'b')
        with self.assertRaises(ValueError): p.edit(b, 'code', 'a-1')                    # codes are unique, even in another letter case
        with self.assertRaises(ValueError): p.move(a, a)
        c = p.add('dir', 'c', parent=a)
        with self.assertRaises(ValueError): p.move(a, c)                                  # a folder cannot go into its own subtree
        with self.assertRaises(ValueError): p.edit(a, 'title', '  ')


    def test_manual_registration_date_is_preserved(self):
        p = Project(mk()); a = p.add('file', 'نامه', ext='.pdf')
        p.edit(a, 'registered', 'نامه‌نگاری ۱۴۰۵/۰۹/۱۶ - الف')
        row = next(x for x in p.rows() if x['id'] == a)
        self.assertEqual(row['registered'], 'نامه‌نگاری ۱۴۰۵/۰۹/۱۶ - الف')

if __name__ == '__main__':
    unittest.main()
