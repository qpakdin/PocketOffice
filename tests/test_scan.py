import os, sys, tempfile, unittest, shutil, time
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from execdesk.project import Project


def mk(files):
    root = Path(tempfile.mkdtemp())
    for f, c in files.items():
        p = root / f; p.parent.mkdir(parents=True, exist_ok=True); p.write_text(c)
    return root


class S(unittest.TestCase):
    def test_unregistered_ignores_our_own_files_and_office_locks(self):
        root = mk({'a.txt': '1', '~$a.docx': 'x', 'ExecDesk-index.xlsx': 'x', 'sub/b.txt': '2'}); p = Project(root)
        self.assertEqual(sorted(u['path'] for u in p.unregistered()), ['a.txt', 'sub', 'sub/b.txt'])

    def test_adopt_reads_code_from_the_name_and_registers_parents(self):
        root = mk({'x/y/A-007 - گزارش.pdf': 'z'}); p = Project(root)
        i = p.adopt('x/y/A-007 - گزارش.pdf'); it = p._all()[i]
        self.assertEqual((it['code'], it['title'], it['ext']), ('A-007', 'گزارش', '.pdf')); self.assertEqual(sorted(r['title'] for r in p.rows() if r['kind'] == 'dir'), ['x', 'y'])
        self.assertEqual(p.state()['pending'], 0)                                            # the disk already matches the register: nothing to do

    def test_adopt_all_and_state_is_calm_for_a_self_describing_disk(self):
        root = mk({'A-001 - one/B-001 - two.txt': '1', 'plain.txt': '2'}); p = Project(root)
        self.assertEqual(p.adopt_all(), 3); self.assertEqual(p.state()['pending'], 0)
        self.assertEqual(p.plan()['ops'], [])

    def test_duplicate_code_on_disk_is_not_adopted_twice(self):
        root = mk({'A-001 - one.txt': '1', 'A-001 - two.txt': '2'}); p = Project(root); p.adopt_all()
        self.assertEqual(sorted(r['code'] for r in p.rows()), ['', 'A-001'])

    def test_change_feed_baseline_new_missing_modified_reappeared(self):
        root = mk({'a.txt': 'aa', 'b.txt': 'bb'}); p = Project(root); p.adopt('a.txt'); r = p.scan()
        self.assertTrue(r['baseline']); self.assertEqual(p.changes_feed()['total'], 0)                         # baseline is silent
        (root / 'c.txt').write_text('new'); (root / 'a.txt').write_text('changed size'); os.utime(root / 'a.txt', (time.time() + 50, time.time() + 50))
        p.scan(); f = p.changes_feed()
        self.assertEqual({k: v for k, v in f['counts'].items() if v}, {'new': 1, 'modified': 1})
        p.ack_changes(); self.assertEqual(p.changes_feed()['total'], 0)
        os.rename(root / 'a.txt', root / 'a2.txt'); p.scan(); f = p.changes_feed(); self.assertEqual(f['counts']['missing'], 1); self.assertEqual(f['counts']['new'], 1)
        p.scan(); self.assertEqual(p.changes_feed()['counts']['missing'], 1)                                   # reported once, not on every scan
        os.rename(root / 'a2.txt', root / 'a.txt'); p.scan(); self.assertEqual(p.changes_feed()['counts']['reappeared'], 1)


    def test_missing_items_are_live_even_after_change_log_acknowledged(self):
        root = mk({'before.txt': 'x'}); p = Project(root); i = p.adopt('before.txt'); p.scan()
        (root / 'before.txt').rename(root / 'after.txt'); p.scan(); p.ack_changes()
        self.assertEqual(p.changes_feed()['total'], 0)
        self.assertEqual(p.missing_items()[0]['item_id'], i)
        self.assertEqual(p.unregistered()[0]['path'], 'after.txt')

    def test_relink_suggestion_for_a_file_renamed_outside_the_program(self):
        root = mk({'old name.txt': 'content!', 'other.txt': 'zz'}); p = Project(root); i = p.adopt('old name.txt'); p.scan()
        os.rename(root / 'old name.txt', root / 'moved.txt')
        s = p.suggest_relink(i); self.assertEqual(s[0]['path'], 'moved.txt'); self.assertEqual(s[0]['level'], 'strong')
        p.relink(i, 'moved.txt'); self.assertEqual(p._all()[i]['disk_rel'], 'moved.txt'); self.assertEqual(p._all()[i]['disk_name'], 'moved.txt'); self.assertEqual(p.state()['missing'], 0); self.assertEqual(p.state()['pending'], 0); self.assertEqual(p._all()[i]['title'], 'old name')
        with self.assertRaises(ValueError): p.relink(i, 'nope.txt')


    def test_relink_suggests_same_content_when_timestamp_changes(self):
        root = mk({'old.txt': 'identical payload'}); p = Project(root); i = p.adopt('old.txt'); p.scan()
        os.rename(root / 'old.txt', root / 'renamed.txt')
        os.utime(root / 'renamed.txt', (time.time() + 120, time.time() + 120))
        suggestions = p.suggest_relink(i)
        self.assertEqual(suggestions[0]['path'], 'renamed.txt')
        self.assertIn('SHA-256', suggestions[0]['reason'])

    def test_relink_a_renamed_folder_brings_its_children(self):
        root = mk({'docs/a.txt': '1', 'docs/b.txt': '2'}); p = Project(root); d = p.adopt('docs', recursive=True)
        os.rename(root / 'docs', root / 'documents')
        s = p.suggest_relink(d); self.assertEqual(s[0]['path'], 'documents'); p.relink(d, 'documents')
        self.assertEqual(sorted(r['disk'] for r in p.rows()), ['documents', 'documents/a.txt', 'documents/b.txt']); self.assertEqual(p.state()['missing'], 0)

    def test_relink_refuses_a_path_owned_by_another_item_and_a_type_mismatch(self):
        root = mk({'a.txt': '1', 'b.txt': '2', 'd/x': '3'}); p = Project(root); a = p.adopt('a.txt'); p.adopt('b.txt')
        with self.assertRaises(ValueError): p.relink(a, 'b.txt')
        with self.assertRaises(ValueError): p.relink(a, 'd')

    def test_relink_accepts_absolute_copy_as_path_inside_project_and_repairs_bad_legacy_value(self):
        root = mk({'old.txt': 'same payload', 'folder/new.txt': 'same payload'})
        p = Project(root); i = p.adopt('old.txt')
        # Simulate the malformed relative value previously stored after pasting a drive path.
        p.db.execute("update items set disk_rel='D:/C /002.docx' where id=?", (i,)); p.db.commit()
        p.relink(i, str(root / 'folder' / 'new.txt'))
        self.assertEqual(p._all()[i]['disk_rel'], 'folder/new.txt')
        self.assertEqual(p.missing_items(), [])

    def test_relink_rejects_colon_in_relative_component_before_database_write(self):
        root = mk({'old.txt': 'x'}); p = Project(root); i = p.adopt('old.txt')
        with self.assertRaises(ValueError): p.relink(i, 'D:/C /002.docx')
        self.assertEqual(p._all()[i]['disk_rel'], 'old.txt')


class V(unittest.TestCase):
    def test_validator_catches_damage_done_outside_the_program(self):
        root = mk({'a.txt': '1'}); p = Project(root); a = p.adopt('a.txt'); p.add_note('item', a, 'n'); p.set_tags(a, 'x'); self.assertTrue(p.validate()['ok'])
        p.db.execute("insert into items(id,parent_id,kind,title,created) values('z','ghost','file','orphan','t')")
        p.db.execute("insert into notes(entity,entity_id,body) values('item','ghost-id','x')")
        p.db.execute("insert into items(id,kind,code,title,created) values('d1','file','A-1','x','t'),('d2','file','a-1','y','t')")
        p.db.execute("insert into refs(item_id,kind,value) values('ghost','k','v')"); p.db.commit()
        codes = {i['code'] for i in p.validate()['issues']}
        self.assertTrue({'ORPHAN_PARENT', 'ORPHAN_NOTES', 'DUP_CODE', 'ORPHAN_REFS'} <= codes)
        (root / 'a.txt').unlink(); self.assertIn('MISSING_ON_DISK', {i['code'] for i in p.validate()['issues']})

    def test_backup_is_a_verified_copy_and_names_never_collide(self):
        root = mk({'a.txt': '1'}); p = Project(root); p.adopt('a.txt'); b1 = p.backup('x'); b2 = p.backup('x')
        self.assertNotEqual(b1, b2); import sqlite3; self.assertEqual(sqlite3.connect(b1).execute('select count(*) from items').fetchone()[0], 1); self.assertEqual(len(p.backups()), 2)


if __name__ == '__main__':
    unittest.main()
