"""The register as an Excel workbook or JSON file, and back. Export is read-only. Import is a PREVIEW first (done on a throw-away copy of the database,
so the preview cannot disagree with the result), then APPLY (automatic backup, all-or-nothing unless the user chooses to skip bad rows).
Editing a cell is editing the register: a changed code/title or parent means the file will be renamed/moved when the disk is brought in line."""
import json, os, shutil, sqlite3, tempfile
from pathlib import Path
from . import util, xlsxlite
from .knowledge import NOTE_TYPES, split_tags
from .scan import INDEX_NAME

COLS = {
    'items': ['id', 'parent_id', 'kind', 'code', 'title', 'ext', 'prefix', 'mark', 'tags', 'registered', 'status', 'path', 'disk', 'state', 'size', 'delete'],
    'notes': ['id', 'entity', 'entity_id', 'item_code', 'type', 'title', 'body', 'pinned', 'delete'],
    'reminders': ['id', 'entity', 'entity_id', 'item_code', 'title', 'text', 'due', 'repeat', 'status', 'delete'],
    'refs': ['id', 'item_id', 'item_code', 'kind', 'value', 'delete'],
    'dossiers': ['id', 'code', 'title', 'kind', 'status', 'due', 'pinned', 'note', 'delete'],
    'dossier_items': ['dossier_id', 'dossier_title', 'item_id', 'item_code', 'role', 'delete'],
}
SECTION_FA = {'items': 'ردیف‌ها (پوشه و فایل)', 'notes': 'یادداشت‌ها', 'reminders': 'یادآوری‌ها', 'refs': 'کدهای ارجاع', 'dossiers': 'پرونده‌ها', 'dossier_items': 'پیوست‌های پرونده'}
README = [['راهنما'], ['این فایل دفتر ثبت ExecDesk است. هر برگه یک بخش است؛ سطر اول عنوان ستون‌هاست و نباید تغییر کند.'],
          ['می‌توانید سلول‌ها را ویرایش کنید و سطر جدید اضافه کنید، سپس فایل را از «تنظیمات ← ورود دفتر ثبت» وارد کنید. نخست پیش‌نمایش می‌بینید و بعد اعمال می‌شود؛ پیش از اعمال نسخهٔ پشتیبان ساخته می‌شود.'],
          ['items: تغییر code یا title یعنی تغییر نام فایل/پوشه روی هارد؛ تغییر parent_id یعنی جابه‌جایی. ستون‌های path, disk, state, size فقط برای اطلاع‌اند؛ registered متن آزاد تاریخ/شناسه ثبت است.'],
          ['items: سطر جدید فقط با title (و kind = dir یا file، و در صورت نیاز parent_id) ساخته می‌شود. delete = yes رکورد را به «سطل» می‌برد (فایل هرگز پاک نمی‌شود).'],
          ['tags با ویرگول یا «،» جدا می‌شوند. یادداشت/یادآوری/ارجاع را می‌توان با entity_id یا با item_code به یک ردیف وصل کرد. تاریخ‌ها UTC و به‌شکل 2026-12-05T08:00:00Z هستند.'],
          ['ستونی که خالی بگذارید مقدار قبلی را پاک می‌کند؛ ستونی که کلاً حذف شود دست‌نخورده می‌ماند.']]
TRUE = {'1', 'yes', 'y', 'true', 'x', 'بله', 'حذف'}


def _t(v):
    return '' if v is None else str(v).strip()


class Exchange:
    # ------------------------------------------------------------------ export
    def _sections(self):
        rows = self.rows(trashed=False, check_disk=False) + self.rows(trashed=True, check_disk=False)
        items = [{'id': r['id'], 'parent_id': r['parent_id'] or '', 'kind': r['kind'], 'code': r['code'], 'title': r['title'], 'ext': r['ext'], 'prefix': r['prefix'], 'mark': r['mark'], 'tags': r['tags'].replace('، ', '، '), 'registered': r.get('registered', ''),
                  'status': 'trashed' if r['state'] == 'trashed' else 'active', 'path': r['path'], 'disk': r['disk'], 'state': r['state_fa'], 'size': r['size'] or '', 'delete': ''} for r in rows]
        db = self.db
        code = {r['id']: r['code'] for r in db.execute('select id, code from items')}
        notes = [{'id': r['id'], 'entity': r['entity'], 'entity_id': r['entity_id'], 'item_code': code.get(r['entity_id'], '') if r['entity'] == 'item' else '', 'type': r['type'], 'title': r['title'], 'body': r['body'], 'pinned': r['pinned'], 'delete': ''}
                 for r in db.execute('select * from notes where archived is null order by id')]
        rems = [{'id': r['id'], 'entity': r['entity'], 'entity_id': r['entity_id'], 'item_code': code.get(r['entity_id'], '') if r['entity'] == 'item' else '', 'title': r['title'], 'text': r['text'], 'due': r['due'], 'repeat': r['repeat'], 'status': r['status'], 'delete': ''}
                for r in db.execute("select * from reminders where status in ('pending','snoozed') order by due")]
        refs = [{'id': r['id'], 'item_id': r['item_id'], 'item_code': code.get(r['item_id'], ''), 'kind': r['kind'], 'value': r['value'], 'delete': ''} for r in db.execute('select * from refs order by id')]
        dos = [{'id': r['id'], 'code': r['code'], 'title': r['title'], 'kind': r['kind'], 'status': r['status'], 'due': r['due'], 'pinned': r['pinned'], 'note': r['note'], 'delete': ''} for r in db.execute('select * from dossiers order by created')]
        dt = {r['id']: r['title'] for r in db.execute('select id,title from dossiers')}
        di = [{'dossier_id': r['dossier_id'], 'dossier_title': dt.get(r['dossier_id'], ''), 'item_id': r['item_id'], 'item_code': code.get(r['item_id'], ''), 'role': r['role'], 'delete': ''} for r in db.execute('select * from dossier_items')]
        return {'items': items, 'notes': notes, 'reminders': rems, 'refs': refs, 'dossiers': dos, 'dossier_items': di}

    def export_index(self, path=None):
        path = Path(path) if path else self.root / INDEX_NAME
        s = self._sections()
        sheets = [('README', README)] + [(k, [COLS[k]] + [[r[c] for c in COLS[k]] for r in s[k]]) for k in COLS]
        tmp = path.with_name(path.name + '.tmp')
        xlsxlite.write(tmp, sheets, rtl=True)
        os.replace(tmp, path)
        return str(path)

    def export_json(self, path):
        s = self._sections()
        for r in s['items']:
            r['tags'] = split_tags(r['tags'])
        for r in s['notes']:
            r['pinned'] = bool(r['pinned'])
        for r in s['dossiers']:
            r['pinned'] = bool(r['pinned'])
        Path(path).write_text(json.dumps({'format': 'execdesk-index', 'version': 1, 'exported': util.now_utc(), 'root': str(self.root), **s}, ensure_ascii=False, indent=2), encoding='utf-8')
        return str(path)

    def _after_apply(self):
        if self.get('auto_index', '1') == '1':
            try:
                self.export_index()
            except Exception:
                pass                                                         # the index workbook is a convenience; never block a file operation for it

    # ------------------------------------------------------------------ import
    @staticmethod
    def read_index(path):
        path = Path(path)
        if path.stat().st_size > 200 * 1024 * 1024:
            raise ValueError('فایل بیش از حد بزرگ است')
        data = {}
        if path.suffix.lower() == '.json':
            try:
                j = json.loads(path.read_text(encoding='utf-8'))
            except (ValueError, UnicodeDecodeError) as e:
                raise ValueError('فایل JSON سالم نیست') from e
            if not isinstance(j, dict) or j.get('format') != 'execdesk-index':
                raise ValueError('این فایل، دفتر ثبت ExecDesk نیست')
            for k in COLS:
                data[k] = [{kk: ('،'.join(v) if isinstance(v, list) else ('1' if v is True else '0' if v is False else _t(v))) for kk, v in row.items() if kk in COLS[k]} for row in j.get(k, []) if isinstance(row, dict)]
        elif path.suffix.lower() == '.xlsx':
            for name, rows in xlsxlite.read(path):
                key = next((k for k in COLS if k == name.strip().lower()), None)
                if not key or not rows:
                    continue
                head = [h.strip().lower() for h in rows[0]]
                keys = [next((c for c in COLS[key] if c.lower() == h), None) for h in head]
                data[key] = [{keys[c]: _t(row[c]) for c in range(len(keys)) if keys[c]} for row in rows[1:] if any(_t(x) for x in row)]
        else:
            raise ValueError('فقط فایل‌های xlsx و json پذیرفته می‌شوند')
        if not any(data.values()):
            raise ValueError('فایل هیچ ردیفی برای ورود ندارد')
        return data

    def import_index(self, path, apply=False, skip_errors=False):
        data = self.read_index(path)
        tmp = Path(tempfile.mkdtemp(prefix='execdesk-preview-'))
        try:
            out = sqlite3.connect(str(tmp / 'project.db'))
            self.db.backup(out); out.close()
            clone = type(self)(self.root, meta=tmp)
            try:
                report = clone._run_import(data)
            finally:
                clone.db.close()
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
        report['mode'] = 'preview'
        if not apply:
            return report
        if report['error_count'] and not skip_errors:
            report['mode'] = 'refused'
            return report
        report['backup'] = self.backup('before-import')
        self._hold += 1
        try:
            self._run_import(data)
        finally:
            self._hold -= 1
        report['mode'] = 'applied'
        report['disk'] = self._after()
        return report

    def _run_import(self, data):
        stats = {k: {'created': 0, 'updated': 0, 'unchanged': 0, 'deleted': 0, 'rows': len(data.get(k, []))} for k in COLS}
        errors = []
        self._hold += 1

        def bad(sec, i, msg):
            errors.append({'section': sec, 'row': i + 2, 'msg': msg})

        def res(table, key):                                                  # find an item by id, then by (case-insensitive) code
            return None
        try:
            for i, r in enumerate(data.get('items', [])):
                try:
                    self._imp_item(r, stats['items'])
                except ValueError as e:
                    bad('items', i, str(e))
            by_code = lambda c: next((x['id'] for x in self.db.execute("select id from items where status='active' and lower(code)=lower(?)", (c,))), None) if c else None

            def target(r, idkey='entity_id'):
                ent = _t(r.get('entity')) or 'item'
                eid = _t(r.get(idkey)) or _t(r.get('item_id'))
                if not eid and ent == 'item':
                    eid = by_code(_t(r.get('item_code'))) or ''
                if not eid or not self._entity_ok(ent, eid):
                    raise ValueError('ردیف یا پرونده‌ی مربوط پیدا نشد')
                return ent, eid
            for i, r in enumerate(data.get('notes', [])):
                try:
                    self._imp_note(r, stats['notes'], target)
                except ValueError as e:
                    bad('notes', i, str(e))
            for i, r in enumerate(data.get('reminders', [])):
                try:
                    self._imp_rem(r, stats['reminders'], target)
                except ValueError as e:
                    bad('reminders', i, str(e))
            for i, r in enumerate(data.get('refs', [])):
                try:
                    self._imp_ref(r, stats['refs'], by_code)
                except ValueError as e:
                    bad('refs', i, str(e))
            for i, r in enumerate(data.get('dossiers', [])):
                try:
                    self._imp_dossier(r, stats['dossiers'])
                except ValueError as e:
                    bad('dossiers', i, str(e))
            for i, r in enumerate(data.get('dossier_items', [])):
                try:
                    self._imp_di(r, stats['dossier_items'], by_code)
                except ValueError as e:
                    bad('dossier_items', i, str(e))
        finally:
            self._hold -= 1
        return {'summary': stats, 'errors': errors[:300], 'error_count': len(errors), 'sections': SECTION_FA}

    # -- per-section row handlers (each raises ValueError for a bad row) --
    def _imp_item(self, r, st):
        its = self._all()
        iid = _t(r.get('id')); code = _t(r.get('code'))
        rid = None
        if iid:
            if iid not in its:
                raise ValueError('شناسه‌ی ناشناخته: ' + iid)
            rid = iid
        # a row WITHOUT an id is always a new row (a code clash is reported by add()); we never silently
        # rewrite an existing item just because a hand-typed code happens to match it
        if _t(r.get('delete')).lower() in TRUE:
            if rid and its[rid]['status'] == 'active':
                self.trash(rid); st['deleted'] += 1
            return
        changed = False
        if rid is None:
            title = _t(r.get('title'))
            if not title:
                raise ValueError('ردیف جدید باید عنوان داشته باشد')
            kind = _t(r.get('kind')).lower() or ('file' if _t(r.get('ext')) else 'dir')
            if kind not in ('dir', 'file'):
                raise ValueError('kind باید dir یا file باشد')
            parent = _t(r.get('parent_id')) or None
            rid = self.add(kind, title, parent=parent, code=code, ext=_t(r.get('ext')), prefix=_t(r.get('prefix')))
            if _t(r.get('mark')):
                self.edit(rid, 'mark', _t(r.get('mark')))
            if _t(r.get('tags')):
                self.set_tags(rid, _t(r.get('tags')))
            if _t(r.get('registered')):
                self.edit(rid, 'registered', _t(r.get('registered')))
            st['created'] += 1
            return
        it = its[rid]
        for f in ('code', 'title', 'ext', 'prefix', 'mark', 'registered'):
            if f in r:
                v = _t(r[f]); v = ('.' + v) if f == 'ext' and v and not v.startswith('.') else v
                if v != (it[f] or ''):
                    self.edit(rid, f, v); changed = True
        if 'parent_id' in r:
            pid = _t(r['parent_id']) or None
            if pid != it['parent_id']:
                self.move(rid, pid); changed = True
        if 'tags' in r and set(x.lower() for x in split_tags(r['tags'])) != set(x.lower() for x in self.tags_of(rid)):
            self.set_tags(rid, r['tags']); changed = True
        if 'status' in r:
            s = _t(r['status']).lower()
            if s == 'trashed' and it['status'] == 'active':
                self.trash(rid); changed = True
            elif s == 'active' and it['status'] == 'trashed':
                self.restore(rid); changed = True
        st['updated' if changed else 'unchanged'] += 1

    def _imp_note(self, r, st, target):
        nid = _t(r.get('id'))
        if _t(r.get('delete')).lower() in TRUE:
            if nid:
                self.archive_note(int(nid)); st['deleted'] += 1
            return
        if nid:
            row = self.db.execute('select * from notes where id=? and archived is null', (int(nid),)).fetchone() if nid.isdigit() else None
            if not row:
                raise ValueError('یادداشت ناشناخته: ' + nid)
            ch = {}
            for k in ('type', 'title', 'body'):
                if k in r and _t(r[k]) != (row[k] or ''):
                    ch[k] = _t(r[k])
            if 'pinned' in r and (_t(r['pinned']).lower() in TRUE) != bool(row['pinned']):
                ch['pinned'] = _t(r['pinned']).lower() in TRUE
            if ch:
                self.update_note(int(nid), **ch); st['updated'] += 1
            else:
                st['unchanged'] += 1
            return
        ent, eid = target(r)
        typ = _t(r.get('type')) or 'note'
        if self.db.execute("select 1 from notes where entity=? and entity_id=? and body=? and type=? and archived is null", (ent, eid, _t(r.get('body')), typ)).fetchone():
            st['unchanged'] += 1; return
        self.add_note(ent, eid, _t(r.get('body')), typ, _t(r.get('title')), _t(r.get('pinned')).lower() in TRUE); st['created'] += 1

    def _imp_rem(self, r, st, target):
        rid = _t(r.get('id'))
        if _t(r.get('delete')).lower() in TRUE:
            if rid.isdigit():
                self.set_reminder(int(rid), 'dismissed'); st['deleted'] += 1
            return
        if rid:
            row = self.db.execute('select * from reminders where id=?', (int(rid),)).fetchone() if rid.isdigit() else None
            if not row:
                raise ValueError('یادآوری ناشناخته: ' + rid)
            ch = {k: _t(r[k]) for k in ('title', 'text', 'due', 'repeat') if k in r and _t(r[k]) != (row[k] or '')}
            stc = _t(r.get('status')).lower() if 'status' in r else ''
            if ch:
                self.update_reminder(int(rid), **ch)
            if stc in ('done', 'dismissed') and stc != row['status']:
                self.set_reminder(int(rid), stc); ch['status'] = stc
            st['updated' if ch else 'unchanged'] += 1
            return
        ent, eid = target(r)
        if self.db.execute("select 1 from reminders where entity=? and entity_id=? and title=? and due=? and status in ('pending','snoozed')", (ent, eid, _t(r.get('title')), _t(r.get('due')))).fetchone():
            st['unchanged'] += 1; return
        self.add_reminder(ent, eid, _t(r.get('title')), _t(r.get('due')), _t(r.get('text')), _t(r.get('repeat'))); st['created'] += 1

    def _imp_ref(self, r, st, by_code):
        rid = _t(r.get('id'))
        if _t(r.get('delete')).lower() in TRUE:
            if rid.isdigit():
                self.remove_ref(int(rid)); st['deleted'] += 1
            return
        if rid:
            row = self.db.execute('select * from refs where id=?', (int(rid),)).fetchone() if rid.isdigit() else None
            if not row:
                raise ValueError('ارجاع ناشناخته: ' + rid)
            k, v = (_t(r['kind']) if 'kind' in r else row['kind']), (_t(r['value']) if 'value' in r else row['value'])
            if (k, v) == (row['kind'], row['value']):
                st['unchanged'] += 1
            else:
                if not k or not v:
                    raise ValueError('نوع و مقدار ارجاع لازم است')
                self.db.execute('update refs set kind=?, value=? where id=?', (k, v, int(rid))); self.db.commit(); self._reindex(row['item_id']); st['updated'] += 1
            return
        iid = _t(r.get('item_id')) or by_code(_t(r.get('item_code')))
        if not iid or not self._entity_ok('item', iid):
            raise ValueError('ردیف مربوط پیدا نشد')
        if self.db.execute('select 1 from refs where item_id=? and kind=? and value=?', (iid, _t(r.get('kind')), _t(r.get('value')))).fetchone():
            st['unchanged'] += 1; return
        self.add_ref(iid, _t(r.get('kind')), _t(r.get('value'))); st['created'] += 1

    def _imp_dossier(self, r, st):
        did = _t(r.get('id'))
        row = self.db.execute('select * from dossiers where id=?', (did,)).fetchone() if did else None
        if did and not row:
            raise ValueError('پرونده‌ی ناشناخته: ' + did)
        if not row and _t(r.get('code')):
            row = self.db.execute('select * from dossiers where lower(code)=lower(?)', (_t(r.get('code')),)).fetchone()
        if not row and _t(r.get('title')) and not did:
            row = self.db.execute('select * from dossiers where title=?', (_t(r.get('title')),)).fetchone()
        if _t(r.get('delete')).lower() in TRUE:
            if row:
                self.dossier_delete(row['id']); st['deleted'] += 1
            return
        if not row:
            d = self.dossier_add(_t(r.get('title')), _t(r.get('kind')) or 'اجرایی', _t(r.get('due')), _t(r.get('note')), _t(r.get('pinned')).lower() in TRUE, _t(r.get('code')))
            if _t(r.get('status')) in ('hold', 'done'):
                self.dossier_set(d, 'status', _t(r.get('status')))
            st['created'] += 1; return
        ch = False
        for k in ('title', 'code', 'kind', 'status', 'due', 'note'):
            if k in r and _t(r[k]) != (row[k] or '') and not (k == 'status' and not _t(r[k])):
                self.dossier_set(row['id'], k, _t(r[k])); ch = True
        if 'pinned' in r and (_t(r['pinned']).lower() in TRUE) != bool(row['pinned']):
            self.dossier_set(row['id'], 'pinned', _t(r['pinned']).lower() in TRUE); ch = True
        st['updated' if ch else 'unchanged'] += 1

    def _imp_di(self, r, st, by_code):
        did = _t(r.get('dossier_id'))
        if not did and _t(r.get('dossier_title')):
            x = self.db.execute('select id from dossiers where title=?', (_t(r.get('dossier_title')),)).fetchone(); did = x[0] if x else ''
        iid = _t(r.get('item_id')) or by_code(_t(r.get('item_code')))
        if not did or not self._entity_ok('dossier', did) or not iid or not self._entity_ok('item', iid):
            raise ValueError('پرونده یا ردیف پیدا نشد')
        linked = self.db.execute('select role from dossier_items where dossier_id=? and item_id=?', (did, iid)).fetchone()
        if _t(r.get('delete')).lower() in TRUE:
            if linked:
                self.dossier_unlink(did, iid); st['deleted'] += 1
            return
        role = _t(r.get('role'))
        if linked and linked[0] == role:
            st['unchanged'] += 1; return
        self.dossier_link(did, iid, role); st['updated' if linked else 'created'] += 1
