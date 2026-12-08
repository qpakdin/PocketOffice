"""Checks the register for damage and for edits made outside the program (SQLite Browser, a half-finished import). It only REPORTS."""
import json, os
from . import util
from .util import nk


class Validate:
    def validate(self, full=False):
        issues = []

        def add(level, code, msg, n=1):
            issues.append({'level': level, 'code': code, 'msg': msg, 'n': n})
        db = self.db
        r = db.execute('pragma integrity_check' if full else 'pragma quick_check').fetchall()
        if r and r[0][0] != 'ok':
            add('error', 'INTEGRITY', '؛ '.join(x[0] for x in r[:3]))
            return {'ok': False, 'issues': issues}
        its = self._all()
        orphan = [i for i, it in its.items() if it['parent_id'] and it['parent_id'] not in its]
        if orphan:
            add('error', 'ORPHAN_PARENT', 'ردیف‌هایی که والدشان وجود ندارد', len(orphan))
        loops = 0
        for i in its:
            if self._is_desc(i, its[i]['parent_id'], its) if its[i]['parent_id'] else False:
                loops += 1
        if loops:
            add('error', 'LOOP', 'حلقه در درخت پوشه‌ها', loops)
        dup = db.execute("select lower(code) c, count(*) n from items where code!='' and status='active' group by lower(code) having n>1").fetchall()
        if dup:
            add('error', 'DUP_CODE', 'کد تکراری: ' + '، '.join(r['c'] for r in dup[:5]), len(dup))
        files_under_file = [i for i, it in its.items() if it['parent_id'] in its and its[it['parent_id']]['kind'] == 'file']
        if files_under_file:
            add('error', 'FILE_PARENT', 'زیرمجموعه‌ی یک «فایل»', len(files_under_file))
        same = {}
        for it in its.values():
            if it['disk_rel']:
                same.setdefault(nk(it['disk_rel']), []).append(it['id'])
        share = [k for k, v in same.items() if len(v) > 1]
        if share:
            add('error', 'SHARED_PATH', 'چند ردیف به یک مسیر روی هارد اشاره می‌کنند', len(share))
        for t, col, ent in (('notes', 'entity_id', None), ('reminders', 'entity_id', None)):
            n = db.execute(f"select count(*) from {t} where (entity='item' and entity_id not in (select id from items)) or (entity='dossier' and entity_id not in (select id from dossiers))").fetchone()[0]
            if n:
                add('error', 'ORPHAN_' + t.upper(), f'{t}: رکوردهایی که به ردیف یا پرونده‌ی حذف‌شده اشاره می‌کنند', n)
        for sql, code, msg in (('select count(*) from item_tags where item_id not in (select id from items) or tag_id not in (select id from tags)', 'ORPHAN_TAGS', 'برچسب‌های یتیم'),
                               ('select count(*) from refs where item_id not in (select id from items)', 'ORPHAN_REFS', 'کدهای ارجاع یتیم'),
                               ('select count(*) from dossier_items where dossier_id not in (select id from dossiers) or item_id not in (select id from items)', 'ORPHAN_DOSSIER_ITEMS', 'پیوست‌های یتیم پرونده'),
                               ("select count(*) from document_links where source_item_id not in (select id from items) or (target_type='item' and target_id not in (select id from items)) or (target_type='dossier' and target_id not in (select id from dossiers))", 'ORPHAN_DOCUMENT_LINKS', 'ارتباطات سند یتیم')):
            n = db.execute(sql).fetchone()[0]
            if n:
                add('error', code, msg, n)
        n_ext = db.execute('select count(*) from external_links where source_item_id not in (select id from items)').fetchone()[0]
        if n_ext:
            add('error', 'ORPHAN_EXTERNAL_LINKS', 'پیوندهای بین‌پروژه‌ای یتیم', n_ext)
        miss = [i for i, it in its.items() if it['disk_rel'] and it['status'] == 'active' and not self._on_disk(it['disk_rel'])]
        if miss:
            add('warning', 'MISSING_ON_DISK', 'ردیف‌هایی که فایلشان در محل ثبت‌شده نیست', len(miss))
        n_idx = db.execute('select count(*) from search').fetchone()[0]
        if n_idx != len(its):
            add('warning', 'SEARCH_STALE', 'نمایهٔ جست‌وجو با ردیف‌ها هم‌خوان نیست (با «بازسازی نمایه» اصلاح می‌شود)', abs(n_idx - len(its)))
        if db.execute("select count(*) from journal where state='pending'").fetchone()[0]:
            add('warning', 'JOURNAL_PENDING', 'عملیات نیمه‌تمام در دفتر ثبت‌شده است')
        return {'ok': not any(x['level'] == 'error' for x in issues), 'issues': issues}

    def backup(self, label=''):
        """A consistent copy of the database in _ExecDesk/backups (SQLite online backup, safe while the program is running)."""
        import sqlite3, time
        d = self.meta / 'backups'
        d.mkdir(parents=True, exist_ok=True)
        base = f'backup{"-" + label if label else ""}-{time.strftime("%Y%m%d-%H%M%S")}'
        dst, n = d / (base + '.db'), 2
        while dst.exists():
            dst = d / f'{base}-{n}.db'; n += 1
        out = sqlite3.connect(str(dst))
        with out:
            self.db.backup(out)
        chk = out.execute('pragma quick_check').fetchone()[0]
        out.close()
        if chk != 'ok':
            dst.unlink(missing_ok=True)
            raise OSError('نسخهٔ پشتیبان تأیید نشد')
        return str(dst)

    def backups(self):
        d = self.meta / 'backups'
        return [{'name': f.name, 'size': f.stat().st_size, 'mtime': f.stat().st_mtime} for f in sorted(d.glob('*.db'), key=lambda f: -f.stat().st_mtime)] if d.exists() else []
