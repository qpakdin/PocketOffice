import sys, tempfile, unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from execdesk import util
from execdesk.project import Project
util.LOCAL_OFFSET_MIN = 210


def proj():
    return Project(Path(tempfile.mkdtemp()))


class K(unittest.TestCase):
    def test_typed_notes_pin_edit_archive(self):
        p = proj(); a = p.add('file', 'نامه', ext='.pdf')
        n1 = p.add_note('item', a, 'پیگیری مصوبه', 'important', 'عنوان', True); n2 = p.add_note('item', a, 'دوم')
        self.assertEqual([n['id'] for n in p.notes_of('item', a)], [n1, n2])              # pinned first
        p.update_note(n2, body='ویرایش شد', type='warning'); self.assertEqual(p.notes_of('item', a)[1]['body'], 'ویرایش شد')
        p.update_note(n2, type='confidential', title='محرمانه', pinned=True)
        self.assertEqual(next(n for n in p.notes_of('item', a) if n['id'] == n2)['type'], 'confidential')
        p.archive_note(n1); self.assertEqual(len(p.notes_of('item', a)), 1)
        with self.assertRaises(ValueError): p.add_note('item', a, '  ')
        with self.assertRaises(ValueError): p.add_note('item', 'nope', 'x')
        with self.assertRaises(ValueError): p.add_note('item', a, 'x', 'weird')

    def test_reminders_notifications_snooze_done_repeat(self):
        p = proj(); a = p.add('file', 'a', ext='.txt'); d = p.dossier_add('جلسه')
        r1 = p.add_reminder('item', a, 'پیگیری', '2026-11-28T09:00:00Z'); r2 = p.add_reminder('dossier', d, 'ارسال', '2026-12-03T09:00:00Z', repeat='weekly'); p.add_reminder('item', a, 'دور', '2027-06-01T09:00:00Z')
        n = p.notifications(now='2026-11-29T12:00:00Z')
        self.assertEqual([x['title'] for x in n['due']], ['پیگیری']); self.assertEqual([x['title'] for x in n['upcoming']], ['ارسال']); self.assertIn('پرونده: جلسه', n['upcoming'][0]['label'])
        p.update_reminder(r1, title='پیگیری اصلاح‌شده', repeat='daily'); self.assertEqual(p.reminders_of('item', a)[0]['title'], 'پیگیری اصلاح‌شده')
        p.set_reminder(r1, 'snoozed', '2026-12-01T09:00:00Z'); n = p.notifications(now='2026-11-29T12:00:00Z'); self.assertEqual(n['due'], []); self.assertEqual(len(n['upcoming']), 2)
        nxt = p.set_reminder(r2, 'done'); self.assertGreater(nxt, util.now_utc())                               # weekly: next one is in the future
        with self.assertRaises(ValueError): p.add_reminder('item', a, 'x', 'tomorrow')
        with self.assertRaises(ValueError): p.set_reminder(r1, 'snoozed', None)

    def test_tags_refs_search_persian(self):
        p = proj(); a = p.add('file', 'صورتجلسه آبان', ext='.docx', code='M-001'); b = p.add('file', 'بودجه', ext='.xlsx', code='B-002')
        p.set_tags(a, 'جلسه، مدیریت؛ جلسه'); p.add_ref(a, 'شمارهٔ نامه', '77/ن/1405'); p.add_note('item', b, 'هماهنگی با مالی')
        self.assertEqual(p.tags_of(a), ['جلسه', 'مدیریت']); self.assertEqual(p.all_tags()[0]['n'], 1)
        for q, want in [('M-001', a), ('صورتجلسه', a), ('مدیریت', a), ('77', a), ('1405', a), ('مالی', b), ('b-0', b), ('كتاب', None), ('صورت', a)]:
            self.assertEqual(p.search(q), [want] if want else [], q)
        self.assertEqual(p.search('۷۷'), [a])                                                                 # Persian digits find ASCII digits
        p.edit(a, 'title', 'گزارش'); self.assertEqual(p.search('صورتجلسه'), []); self.assertEqual(p.search('گزارش'), [a])    # index follows edits
        p.archive_note(p.notes_of('item', b)[0]['id']); self.assertEqual(p.search('مالی'), [])
        self.assertEqual(p.search('"(*) OR -x:'), [])                                                         # query syntax cannot break the index

    def test_dossier_buckets_and_log(self):
        p = proj(); a = p.add('file', 'a', ext='.txt')
        d1 = p.dossier_add('عقب‌افتاده', due='2026-11-01T00:00:00Z'); d2 = p.dossier_add('فوری', pinned=True); d3 = p.dossier_add('عادی'); d4 = p.dossier_add('بسته'); p.dossier_set(d4, 'status', 'done')
        got = {d['title']: d['bucket'] for d in p.dossiers(now='2026-11-29T12:00:00Z')}
        self.assertEqual(got, {'عقب‌افتاده': 'overdue', 'فوری': 'top', 'عادی': 'normal', 'بسته': 'done'})
        p.db.execute("update dossier_log set ts='2026-10-01T00:00:00Z' where dossier_id=?", (d3,)); p.db.commit()
        self.assertEqual({d['title']: d['bucket'] for d in p.dossiers(now='2026-11-29T12:00:00Z')}['عادی'], 'stagnant')
        p.dossier_link(d1, a, 'ضمیمه'); p.dossier_link(d2, a, 'مرجع دوم'); self.assertEqual(len(p.dossiers_for_item(a)), 2); o = p.dossier_open(d1); self.assertEqual(len(o['items']), 1); self.assertTrue(any('پیوست' in l['text'] for l in o['log']))
        p.add_note('dossier', d1, 'هماهنگی'); p.add_reminder('dossier', d1, 'ارسال', '2026-12-03T09:00:00Z'); o = p.dossier_open(d1); self.assertEqual((len(o['notes']), len(o['reminders'])), (1, 1))
        p.dossier_delete(d1); self.assertEqual(p.db.execute("select count(*) from notes where entity='dossier'").fetchone()[0], 0); self.assertTrue(p.db.execute('select 1 from items where id=?', (a,)).fetchone())


    def test_document_relationships_registration_search_and_report(self):
        p = proj(); a = p.add('file', 'نامه اصلی', ext='.pdf', code='L-01'); b = p.add('file', 'پاسخ نامه', ext='.docx', code='L-02'); d = p.dossier_add('پرونده قرارداد', code='D-9')
        p.edit(a, 'registered', '۱۴۰۵/۰۹/۱۶'); p.edit(a, 'mark', 'محرمانه ویژه')
        p.document_link_add(a, 'item', b, 'chain')
        p.document_link_add(a, 'dossier', d, 'attachment')
        p.document_link_add(b, 'item', a, 'reference')
        links = p.document_links_for_item(a)
        self.assertEqual(len(links), 3)
        self.assertEqual(p.search('۱۴۰۵/۰۹/۱۶'), [a])
        self.assertEqual(p.search('محرمانه ویژه'), [a])
        self.assertEqual(set(p.search('پاسخ نامه')), {a, b})
        rows = {r['id']: r for r in p.rows(check_disk=False)}
        self.assertEqual(rows[a]['document_n'], 3)
        self.assertEqual(rows[a]['chain_n'], 1)
        self.assertEqual(rows[a]['attachment_n'], 1)
        rep = p.report('document_links', {})
        self.assertEqual(rep['sections'][0]['rows'][0][1], 3)
        link_id = next(x['id'] for x in links if x['relation_type'] == 'chain')
        p.document_link_remove(link_id)
        self.assertEqual(set(p.search('پاسخ نامه')), {a, b})
        p.delete_permanently(a)
        self.assertEqual(p.search('نامه اصلی'), [])
        self.assertEqual(p.db.execute('select count(*) from document_links where source_item_id=? or (target_type=\'item\' and target_id=?)', (a, a)).fetchone()[0], 0)


    def test_v5_upgrade_migrates_legacy_dossier_attachments(self):
        root = Path(tempfile.mkdtemp()); p = Project(root)
        item = p.add('file', 'نامه قدیمی', ext='.pdf'); dossier = p.dossier_add('پرونده قدیمی'); p.dossier_link(dossier, item)
        p.db.execute('drop table document_links'); p.db.execute('pragma user_version=5'); p.db.commit(); p.db.close()
        p2 = Project(root)
        rows = p2.document_links_for_item(item)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]['relation_type'], 'attachment')
        self.assertEqual(rows[0]['target_id'], dossier)
        self.assertTrue(list((root / '_ExecDesk' / 'backups').glob('before-upgrade-*.db')))

    def test_jalali_display(self):
        self.assertEqual(util.jalali('2026-12-02T11:00:00Z'), '1405/09/11 14:30')


if __name__ == '__main__':
    unittest.main()
