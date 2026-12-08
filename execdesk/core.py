"""The heart: a register of items (folders and files) in which every item has an identity, a code and a title, and a *computed* place on the disk.
The register tracks identity and metadata while the disk tracks physical existence. Changes flow both ways through `plan()`/`apply()` and explicit scan reconciliation."""
import os, re, time, uuid, json, ctypes
from pathlib import Path
from . import util
from .util import META, exp_name, nk, natural
from .db import open_db

EDITABLE = ('code', 'title', 'ext', 'prefix', 'mark', 'registered')
STATE_FA = {'ok': 'هماهنگ', 'pending': 'در انتظار اعمال', 'missing': 'نیازمند تعیین تکلیف', 'trashed': 'قدیمی', 'nofile': 'بدون فایل'}


class Core:
    def __init__(self, root, meta=None):
        self.root = Path(root).resolve()
        if not self.root.is_dir():
            raise ValueError('پوشه وجود ندارد: ' + str(root))
        self.meta = Path(meta) if meta else self.root / META          # `meta` is only given for throw-away copies (import preview)
        self._hold = 0                                                    # >0 while a bulk operation wants ONE apply at the end
        self.db, self.upgrade_notes = open_db(self.meta)
        self.recover()

    # ------------------------------------------------------------------ settings
    def get(self, k, d=None):
        r = self.db.execute('select v from meta where k=?', (k,)).fetchone()
        return r[0] if r else d

    def set(self, k, v):
        self.db.execute('insert into meta(k,v) values(?,?) on conflict(k) do update set v=excluded.v', (k, str(v)))
        self.db.commit()

    @property
    def managed(self):
        return self.get('managed', '0') == '1'

    def set_managed(self, on):
        self.set('managed', '1' if on else '0')
        return self.apply() if on else None

    def _after(self):
        return self.apply() if self.managed and not self._hold else None

    # ------------------------------------------------------------------ reading
    def _all(self):
        return {r['id']: dict(r) for r in self.db.execute('select * from items')}

    def _expected(self, its):
        memo = {}

        def go(i, seen=()):
            if i in memo:
                return memo[i]
            p = its[i]['parent_id']
            memo[i] = (go(p, seen + (i,)) + '/' if p and p in its and p not in seen else '') + (its[i].get('disk_name') or exp_name(its[i]))
            return memo[i]
        for i in its:
            go(i)
        return memo

    def _is_desc(self, anc, i, its):
        seen = set()
        while i and i not in seen:
            if i == anc:
                return True
            seen.add(i)
            i = its[i]['parent_id'] if i in its else None
        return False

    def _subtree(self, i, its):
        out, stack = [], [i]
        while stack:
            x = stack.pop()
            out.append(x)
            stack += [j for j, it in its.items() if it['parent_id'] == x]
        return out

    def _code_taken(self, code, except_id=None):
        return self.db.execute("select 1 from items where lower(code)=lower(?) and status='active' and id!=?", (code, except_id or '')).fetchone() is not None

    def _log_edit(self, i, field, old, new):
        self.db.execute('insert into edits(ts,item_id,field,old,new) values(?,?,?,?,?)', (util.now_utc(), i, field, old, new))

    # ------------------------------------------------------------------ editing (register side)
    def add(self, kind, title, parent=None, code='', ext='', prefix=''):
        if kind not in ('dir', 'file') or not (title or '').strip():
            raise ValueError('نوع یا عنوان نامعتبر است')
        its = self._all()
        if parent and (parent not in its or its[parent]['kind'] != 'dir'):
            raise ValueError('والد باید یک پوشه باشد')
        if code and self._code_taken(code):
            raise ValueError('این کد قبلاً استفاده شده: ' + code)
        i = uuid.uuid4().hex
        now = util.now_utc()
        self.db.execute('insert into items(id,parent_id,kind,code,title,ext,prefix,created,updated) values(?,?,?,?,?,?,?,?,?)',
                        (i, parent, kind, code, title.strip(), ext if kind == 'file' else '', prefix, now, now))
        self.db.commit()
        if not code and parent and its[parent]['prefix']:
            self.assign_codes(parent, only=[i], _noapply=True)
        self._after()
        return i

    def edit(self, i, field, value, _noapply=False):
        if field not in EDITABLE:
            raise ValueError('این فیلد قابل ویرایش نیست')
        r = self.db.execute('select * from items where id=?', (i,)).fetchone()
        if not r:
            raise ValueError('ردیف پیدا نشد')
        value = (value or '').strip() if field != 'ext' else (value or '').strip()
        if field == 'title' and not value:
            raise ValueError('عنوان نمی‌تواند خالی باشد')
        if field == 'code' and value and self._code_taken(value, i):
            raise ValueError('این کد قبلاً استفاده شده: ' + value)
        if field == 'ext' and value and not value.startswith('.'):
            value = '.' + value
        if r[field] == value:
            return
        self._log_edit(i, field, r[field], value)
        if field in ('code', 'title', 'ext') and r['disk_name']:
            self._log_edit(i, 'disk_name', r['disk_name'], '')
        if field in ('code', 'title', 'ext'):
            self.db.execute(f"update items set {field}=?, disk_name='', updated=? where id=?", (value, util.now_utc(), i))
        else:
            self.db.execute(f'update items set {field}=?, updated=? where id=?', (value, util.now_utc(), i))
        self.db.commit()
        self._reindex(i)
        self._operation_log('edit_metadata', dict(r), str(r[field]), str(value), 'saved')
        if not _noapply:
            self._after()

    def move(self, i, parent):
        its = self._all()
        if i not in its:
            raise ValueError('ردیف پیدا نشد')
        if parent and (parent not in its or its[parent]['kind'] != 'dir'):
            raise ValueError('مقصد باید پوشه باشد')
        if parent and self._is_desc(i, parent, its):
            raise ValueError('انتقال پوشه به داخل خودش ممکن نیست')
        self._log_edit(i, 'parent_id', its[i]['parent_id'], parent or None)
        self.db.execute('update items set parent_id=?, updated=? where id=?', (parent or None, util.now_utc(), i))
        self.db.commit()
        for j in self._subtree(i, its):
            self._reindex(j)
        self._operation_log('move_in_register', its[i], its[i].get('parent_id') or '', parent or '', 'saved')
        self._after()

    def _operation_log(self, action, item, source='', destination='', result='success'):
        """Append-only operational history; never used as live file state."""
        path = self.meta / 'operation-log.jsonl'
        path.parent.mkdir(parents=True, exist_ok=True)
        row = {'ts': util.now_utc(), 'action': action, 'item_id': item.get('id') if item else None,
               'name': ((item.get('code') or '') + ' ' + (item.get('title') or '')).strip() if item else '',
               'source': source or '', 'destination': destination or '', 'result': result}
        with path.open('a', encoding='utf-8') as f:
            f.write(json.dumps(row, ensure_ascii=False) + '\n')

    def _send_to_windows_recycle_bin(self, paths):
        """Move one or more paths to the Windows Recycle Bin in a single shell operation."""
        if os.name != 'nt':
            raise OSError('انتقال به Recycle Bin فقط در ویندوز پشتیبانی می‌شود')
        if isinstance(paths, (str, os.PathLike)):
            paths = [paths]
        paths = [str(x) for x in paths if x]
        if not paths:
            return
        class SHFILEOPSTRUCTW(ctypes.Structure):
            _fields_ = [('hwnd', ctypes.c_void_p), ('wFunc', ctypes.c_uint), ('pFrom', ctypes.c_wchar_p),
                        ('pTo', ctypes.c_wchar_p), ('fFlags', ctypes.c_ushort), ('fAnyOperationsAborted', ctypes.c_int),
                        ('hNameMappings', ctypes.c_void_p), ('lpszProgressTitle', ctypes.c_wchar_p)]
        op = SHFILEOPSTRUCTW()
        op.wFunc = 3  # FO_DELETE
        op.pFrom = '\0'.join(paths) + '\0'  # multi-string; ctypes adds the final NUL
        op.fFlags = 0x0040 | 0x0010 | 0x0004 | 0x0400  # allow undo, no confirm, silent, no error UI
        rc = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
        if rc or op.fAnyOperationsAborted:
            raise OSError(f'Windows Recycle Bin operation failed ({rc})')

    def _purge_item_records(self, ids):
        removed = set(ids)
        surviving_sources = [r['source_item_id'] for r in self.db.execute(
            "select source_item_id from document_links where target_type='item' and target_id in (%s)" % ','.join('?' for _ in ids), tuple(ids))
            if r['source_item_id'] not in removed]
        for item_id in ids:
            self.db.execute("delete from search where item_id=?", (item_id,))
            self.db.execute("delete from notes where entity='item' and entity_id=?", (item_id,))
            self.db.execute("delete from reminders where entity='item' and entity_id=?", (item_id,))
            self.db.execute('delete from item_tags where item_id=?', (item_id,))
            self.db.execute('delete from refs where item_id=?', (item_id,))
            self.db.execute('delete from dossier_items where item_id=?', (item_id,))
            self.db.execute('delete from document_links where source_item_id=?', (item_id,))
            self.db.execute("delete from document_links where target_type='item' and target_id=?", (item_id,))
            self.db.execute('delete from changes where item_id=?', (item_id,))
            self.db.execute('delete from edits where item_id=?', (item_id,))
            self.db.execute('delete from journal where item_id=?', (item_id,))
            self.db.execute('delete from items where id=?', (item_id,))
        self.db.commit()
        for item_id in surviving_sources:
            self._reindex(item_id)

    def delete_permanently(self, i):
        """Confirmed delete: real disk object to Windows Recycle Bin, then remove live DB identity."""
        its = self._all()
        if i not in its:
            raise ValueError('ردیف پیدا نشد')
        ids = self._subtree(i, its)
        item = its[i]
        rel = item.get('disk_rel')
        actual = self.root / rel if rel else None
        if actual and not os.path.lexists(actual):
            raise ValueError('فایل/پوشه در مسیر ثبت‌شده وجود ندارد؛ از تب تغییرات ابتدا مسیر جدید را متصل کنید یا حذف بیرونی را بپذیرید')
        recycled_paths = []
        if actual and os.path.lexists(actual):
            recycled_paths.append(actual)
        if item.get('kind') == 'dir':
            # Descendants may have been moved outside the folder by the user. Recycle those separately.
            prefix = (rel.rstrip('/') + '/') if rel else ''
            present = [its[x].get('disk_rel') for x in ids[1:] if its[x].get('disk_rel') and not (prefix and its[x]['disk_rel'].replace('\\', '/').startswith(prefix)) and os.path.lexists(self.root / its[x]['disk_rel'])]
            recycled_paths.extend(self.root / child_rel for child_rel in present)
        if recycled_paths:
            self._send_to_windows_recycle_bin(recycled_paths)
        self._operation_log('delete', item, rel or '', 'Windows Recycle Bin' if recycled_paths else '', 'success')
        self._purge_item_records(ids)
        self._after()
        return {'deleted': len(ids), 'recycled': bool(recycled_paths)}

    def accept_external_delete(self, i):
        """Accept that an item removed outside ExecDesk should no longer exist in the live register."""
        its = self._all()
        if i not in its:
            raise ValueError('ردیف پیدا نشد')
        ids = self._subtree(i, its)
        item = its[i]
        for x in ids:
            rel = its[x].get('disk_rel')
            if rel and os.path.lexists(self.root / rel):
                raise ValueError('این مورد یا یکی از زیرمجموعه‌های آن هنوز روی هارد وجود دارد؛ ابتدا مسیر را بررسی کنید')
        self._operation_log('accept_external_delete', item, item.get('disk_rel') or '', '', 'accepted')
        self._purge_item_records(ids)
        self._after()
        return {'deleted': len(ids)}

    def trash(self, i):
        its = self._all()
        if i not in its:
            raise ValueError('ردیف پیدا نشد')
        for j in self._subtree(i, its):
            self.db.execute("update items set status='trashed', updated=? where id=?", (util.now_utc(), j))
        self.db.commit()
        self._after()

    def restore(self, i):
        its = self._all()
        if i not in its:
            raise ValueError('ردیف پیدا نشد')
        p = its[i]['parent_id']
        if p and (p not in its or its[p]['status'] == 'trashed'):
            self.db.execute('update items set parent_id=NULL where id=?', (i,))
        for j in self._subtree(i, its):
            self.db.execute("update items set status='active' where id=?", (j,))
        self.db.commit()
        self._after()

    def assign_codes(self, parent, only=None, _noapply=False):
        """Gives every uncoded child of a folder the next code of the folder's prefix (A-001, A-002 ...)."""
        its = self._all()
        pre = its[parent]['prefix']
        if not pre:
            raise ValueError('برای این پوشه «پیشوند کد» تعریف نشده')
        used = [int(m.group(1)) for it in its.values() if it['status'] == 'active' for m in [re.fullmatch(re.escape(pre) + r'-(\d+)', it['code'] or '')] if m]
        n = max(used, default=0)
        kids = sorted([j for j, it in its.items() if it['parent_id'] == parent and not it['code'] and it['status'] == 'active' and (only is None or j in only)],
                      key=lambda j: natural(its[j]['title']))
        for j in kids:
            n += 1
            self._log_edit(j, 'code', '', f'{pre}-{n:03d}')
            self.db.execute('update items set code=? where id=?', (f'{pre}-{n:03d}', j))
            self._reindex(j)
        self.db.commit()
        if not _noapply:
            self._after()
        return len(kids)

    def revert_edit(self, eid):
        e = self.db.execute('select * from edits where id=? and reverted=0', (eid,)).fetchone()
        if not e:
            raise ValueError('این ویرایش قبلاً برگردانده شده یا وجود ندارد')
        if e['field'] == 'parent_id':
            self.move(e['item_id'], e['old'])
        elif e['field'] == 'disk_name':
            self.db.execute('update items set disk_name=?, updated=? where id=?', (e['old'] or '', util.now_utc(), e['item_id']))
            self.db.commit()
            self._after()
        else:
            self.edit(e['item_id'], e['field'], e['old'] or '')
        self.db.execute('update edits set reverted=1 where id=?', (eid,))
        self.db.commit()

    # ------------------------------------------------------------------ the engine
    def _on_disk(self, rel):
        return rel is not None and os.path.lexists(util.longpath(self.root / rel))

    def _run(self, apply, batch=None):
        its = self._all()
        exp = self._expected(its)
        cur = {i: it['disk_rel'] for i, it in its.items()}
        missing = {i for i, r in cur.items() if r and not self._on_disk(r)}
        occ = {nk(r): i for i, r in cur.items() if r}
        ops, issues, vac, dirty = [], [], set(), set()

        def top_trashed(i):
            p = its[i]['parent_id']
            return its[i]['status'] == 'trashed' and not (p and p in its and its[p]['status'] == 'trashed')

        def target(i):
            it = its[i]
            if it['status'] == 'trashed':
                return f"{META}/trash/{i[:8]}_{exp_name(it)}"
            p = it['parent_id']
            if p and p in its and its[p]['status'] == 'active':
                if p in missing or cur.get(p) is None:
                    return None
                return cur[p] + '/' + exp_name(it)
            return exp_name(it)

        def reroot(old, new):
            ok = nk(old)
            for j, r in list(cur.items()):
                if r and (nk(r) == ok or nk(r).startswith(ok + '/')):
                    cur[j] = new + r[len(old):]
                    dirty.add(j)
            occ.clear()
            occ.update({nk(r): j for j, r in cur.items() if r})

        def do(i, src, dst, op):
            jid = None
            if apply:
                self.db.execute("insert into journal(batch,ts,item_id,op,src,dst,state) values(?,?,?,?,?,?, 'pending')", (batch, util.now_utc(), i, op, src, dst))
                jid = self.db.execute('select last_insert_rowid()').fetchone()[0]
                self.db.commit()                                              # written BEFORE touching the disk: a crash can be recovered
                try:
                    d = util.longpath(self.root / dst)
                    if op == 'create':
                        os.makedirs(d, exist_ok=True)
                    else:
                        os.makedirs(os.path.dirname(d), exist_ok=True)
                        s = util.longpath(self.root / src)
                        if os.path.lexists(d) and nk(src) != nk(dst):        # last-moment check: never overwrite
                            raise OSError('مقصد وجود دارد (بازنویسی نمی‌شود)')
                        os.rename(s, d)
                except OSError as e:
                    issues.append({'item': i, 'level': 'error', 'msg': str(e)})
                    self.db.execute("update journal set state='failed', err=? where id=?", (str(e), jid))
                    self.db.commit()
                    return False
            ops.append({'item': i, 'op': op, 'src': src, 'dst': dst})
            if op == 'create':
                cur[i] = dst
                dirty.add(i)
                occ[nk(dst)] = i
            else:
                reroot(src, dst)
                vac.add(nk(src))
            if apply:
                for j in dirty:
                    self.db.execute('update items set disk_rel=? where id=?', (cur[j], j))
                dirty.clear()
                self.db.execute("update journal set state='done' where id=?", (jid,))
                self.db.commit()
            return True

        order = sorted(its, key=lambda i: exp[i].count('/'))
        reported = set()
        for _ in range(4):
            progressed = False
            for i in order:
                it = its[i]
                if it['status'] == 'trashed' and not top_trashed(i):
                    continue
                if i in missing:
                    continue
                dst, src = target(i), cur[i]
                if dst is None or src == dst:
                    continue
                if src is None and it['kind'] == 'file':
                    if i not in reported:
                        issues.append({'item': i, 'level': 'info', 'msg': 'فایلی روی هارد ندارد'})
                        reported.add(i)
                    continue
                o = occ.get(nk(dst))
                if o and o != i:                                              # a registered item stands there (a swap / reorder): park it, it gets its own place later
                    if not do(o, cur[o], f"{META}/stage/{batch or 'preview'}/{o[:8]}", 'stage'):
                        continue
                    progressed = True
                elif o == i:
                    pass                                                      # only the letter case differs: a plain rename
                elif os.path.lexists(util.longpath(self.root / dst)) and not (not apply and nk(dst) in vac):
                    if i not in reported:
                        issues.append({'item': i, 'level': 'error', 'msg': 'مقصد وجود دارد (بازنویسی نمی‌شود): ' + dst})
                        reported.add(i)
                    continue
                if do(i, src, dst, 'create' if src is None else ('trash' if it['status'] == 'trashed' else 'move')):
                    progressed = True
            if not progressed:
                break
        # anything still parked in stage/ means a cycle could not be resolved: say so
        for i, r in cur.items():
            if r and r.startswith(f'{META}/stage/'):
                issues.append({'item': i, 'level': 'error', 'msg': 'در محل موقت ماند؛ دوباره «اعمال» را بزنید'})
        return ops, issues

    def plan(self):
        ops, issues = self._run(False)
        its = self._all()
        for x in ops + issues:
            it = its.get(x['item'])
            x['name'] = f"{it['code']} {it['title']}".strip() if it else '?'
        return {'ops': ops, 'issues': issues}

    def apply(self):
        batch = time.strftime('%Y%m%d-%H%M%S') + '-' + uuid.uuid4().hex[:4]
        ops, issues = self._run(True, batch)
        if ops:
            for op in ops:
                self._operation_log(op.get('op', 'disk_operation'), self._all().get(op.get('item')), op.get('src', ''), op.get('dst', ''), 'applied')
            self._after_apply()
        return {'batch': batch if ops else None, 'done': len(ops), 'issues': issues}

    def _reindex(self, i):
        pass                                                                   # knowledge mixin keeps the search index current

    def _after_apply(self):
        pass                                                                   # exchange mixin refreshes the index workbook

    def undo(self, batch=None):
        r = self.db.execute("select batch from journal where undone=0 and state='done' order by id desc limit 1").fetchone() if not batch else {'batch': batch}
        if not r:
            return {'undone': 0}
        rows = self.db.execute("select * from journal where batch=? and undone=0 and state='done' order by id desc", (r['batch'],)).fetchall()
        n, stopped = 0, None
        for j in rows:
            try:
                if j['op'] == 'create':
                    p = self.root / j['dst']
                    if p.is_dir() and not any(p.iterdir()):
                        p.rmdir()
                    self.db.execute('update items set disk_rel=NULL where id=?', (j['item_id'],))
                else:
                    s, d = self.root / j['dst'], self.root / j['src']
                    if not os.path.lexists(s):
                        stopped = 'مبدأ جابه‌جایی دیگر وجود ندارد: ' + j['dst']
                        break
                    if os.path.lexists(d) and nk(j['src']) != nk(j['dst']):
                        stopped = 'جای قبلی اشغال شده است: ' + j['src']
                        break
                    d.parent.mkdir(parents=True, exist_ok=True)
                    os.rename(s, d)
                    self._reroot_db(j['dst'], j['src'])
                self.db.execute('update journal set undone=1 where id=?', (j['id'],))
                n += 1
            except OSError as e:
                stopped = str(e)
                break
        self.db.commit()
        return {'undone': n, 'stopped': stopped}

    def _reroot_db(self, old, new):
        ok = nk(old)
        for r in self.db.execute('select id, disk_rel from items where disk_rel is not null').fetchall():
            if nk(r['disk_rel']) == ok or nk(r['disk_rel']).startswith(ok + '/'):
                self.db.execute('update items set disk_rel=? where id=?', (new + r['disk_rel'][len(old):], r['id']))

    def recover(self):
        """After a crash: finish or cancel operations whose journal row is still 'pending'."""
        n = 0
        for j in self.db.execute("select * from journal where state='pending' order by id").fetchall():
            src_ok, dst_ok = self._on_disk(j['src']), self._on_disk(j['dst'])
            if j['op'] == 'create':
                if dst_ok:
                    self.db.execute('update items set disk_rel=? where id=?', (j['dst'], j['item_id']))
                state = 'done' if dst_ok else 'failed'
            elif dst_ok and not src_ok:
                self._reroot_db(j['src'], j['dst'])
                state = 'done'
            else:
                state = 'failed'
            self.db.execute('update journal set state=?, err=? where id=?', (state, 'بازیابی پس از توقف ناگهانی', j['id']))
            n += 1
        if n:
            self.db.commit()
        return n

    # ------------------------------------------------------------------ the one table every screen, export and print uses
    def rows(self, trashed=False, check_disk=True):
        its = self._all()
        exp = self._expected(its)
        kids = {}
        for i, it in its.items():
            kids.setdefault(it['parent_id'] if it['parent_id'] in its else None, []).append(i)
        tags = {}
        for r in self.db.execute('select item_id, group_concat(t.name, "، ") from item_tags it join tags t on t.id=it.tag_id group by item_id'):
            tags[r[0]] = r[1]
        notes = dict(self.db.execute("select entity_id, group_concat(body, ' | ') from notes where entity='item' and archived is null group by entity_id").fetchall())
        dossiers = {}
        for dr in self.db.execute('select di.item_id, d.id, d.title, d.code from dossier_items di join dossiers d on d.id=di.dossier_id order by d.title'):
            dossiers.setdefault(dr['item_id'], []).append({'id': dr['id'], 'title': dr['title'], 'code': dr['code']})
        doc_counts = {}
        for dr in self.db.execute("select item_id, sum(n) n, sum(att) attachment_n, sum(ch) chain_n, sum(rf) reference_n from (select source_item_id item_id, count(*) n, sum(relation_type='attachment') att, sum(relation_type='chain') ch, sum(relation_type='reference') rf from document_links group by source_item_id union all select target_id item_id, count(*) n, sum(relation_type='attachment') att, sum(relation_type='chain') ch, sum(relation_type='reference') rf from document_links where target_type='item' group by target_id) group by item_id"):
            doc_counts[dr['item_id']] = dict(document_n=dr['n'], attachment_n=dr['attachment_n'], chain_n=dr['chain_n'], reference_n=dr['reference_n'])
        due = {r[0]: (r[1], r[2]) for r in self.db.execute("select entity_id, min(coalesce(snoozed_until, due)), count(*) from reminders where entity='item' and status in ('pending','snoozed') group by entity_id")}
        out = []

        def walk(parent, depth):
            for i in sorted(kids.get(parent, []), key=lambda j: (its[j]['kind'] != 'dir', natural(its[j]['code'] or its[j]['title']))):
                it = its[i]
                if (it['status'] == 'trashed') != trashed:
                    continue
                cur = it['disk_rel']
                if it['status'] == 'trashed':
                    st = 'trashed'
                elif cur is None:
                    st = 'nofile' if it['kind'] == 'file' else 'pending'
                elif check_disk and not self._on_disk(cur):
                    st = 'missing'
                else:
                    st = 'ok' if nk(cur) == nk(exp[i]) else 'pending'
                out.append({'id': i, 'parent_id': it['parent_id'], 'depth': depth, 'kind': it['kind'], 'kind_fa': 'پوشه' if it['kind'] == 'dir' else 'فایل', 'code': it['code'], 'title': it['title'],
                            'ext': it['ext'], 'prefix': it['prefix'], 'mark': it['mark'], 'path': exp[i], 'disk': cur or '', 'state': st, 'state_fa': STATE_FA[st], 'tags': tags.get(i, ''),
                            'notes_n': len(notes.get(i, '').split(' | ')) if notes.get(i) else 0, 'notes': notes.get(i, ''), 'registered': it.get('registered') or '', 'dossiers': dossiers.get(i, []), 'dossier_n': len(dossiers.get(i, [])), **doc_counts.get(i, {'document_n': 0, 'attachment_n': 0, 'chain_n': 0, 'reference_n': 0}), 'due': due[i][0] if i in due else '', 'rem_n': due[i][1] if i in due else 0, 'size': it['size'], 'mtime': it['mtime'], 'n_children': len(kids.get(i, []))})
                walk(i, depth + 1)
        walk(None, 0)
        if trashed:                                                            # children of a live folder that were trashed alone
            seen = {r['id'] for r in out}
            for i, it in its.items():
                if it['status'] == 'trashed' and i not in seen:
                    out.append({'id': i, 'parent_id': it['parent_id'], 'depth': 0, 'kind': it['kind'], 'kind_fa': 'پوشه' if it['kind'] == 'dir' else 'فایل', 'code': it['code'], 'title': it['title'], 'ext': it['ext'], 'prefix': it['prefix'],
                                'mark': it['mark'], 'path': exp[i], 'disk': it['disk_rel'] or '', 'state': 'trashed', 'state_fa': STATE_FA['trashed'], 'tags': tags.get(i, ''), 'notes_n': len(notes.get(i, '').split(' | ')) if notes.get(i) else 0, 'notes': notes.get(i, ''), 'registered': it.get('registered') or '', 'dossiers': dossiers.get(i, []), 'dossier_n': len(dossiers.get(i, [])), **doc_counts.get(i, {'document_n': 0, 'attachment_n': 0, 'chain_n': 0, 'reference_n': 0}), 'due': '', 'rem_n': 0,
                                'size': it['size'], 'mtime': it['mtime'], 'n_children': len(kids.get(i, []))})
        return out

    def state(self):
        its = self._all()
        exp = self._expected(its)
        act = [i for i, it in its.items() if it['status'] == 'active']
        pending = sum(1 for i in act if its[i]['disk_rel'] is None and its[i]['kind'] == 'dir' or (its[i]['disk_rel'] is not None and nk(its[i]['disk_rel']) != nk(exp[i])))
        missing = sum(1 for i in act if its[i]['disk_rel'] and not self._on_disk(its[i]['disk_rel']))
        return {'open': True, 'root': str(self.root), 'project_id': self.get('project_id', ''), 'workspace_id': self.get('workspace_id', ''), 'managed': self.managed, 'total': len(act), 'pending': pending, 'missing': missing, 'upgrade': self.upgrade_notes}
