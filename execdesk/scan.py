"""The disk side: what is on the hard drive that the register does not know (and the other way round), adopting it, finding where a moved item
went, and a feed of what changed since the user last looked. Scanning only READS the disk."""
import json, os, uuid, hashlib
from . import util
from .util import META, CODE_RE, nk, exp_name

INDEX_NAME = 'ExecDesk-index.xlsx'
BOARD_NAME = 'ExecDesk-board.html'
IGNORED_NAMES = {'thumbs.db', 'desktop.ini', '.ds_store'}


class Scan:
    # ------------------------------------------------------------------ walking
    def _sha256(self, path):
        h = hashlib.sha256()
        with open(util.longpath(path), 'rb') as f:
            for block in iter(lambda: f.read(1024 * 1024), b''):
                h.update(block)
        return h.hexdigest()

    def _ignored(self, name, rel_dir):
        return name.startswith('~$') or name.lower() in IGNORED_NAMES or (rel_dir == '' and (name in (INDEX_NAME, BOARD_NAME, BOARD_NAME.replace('.html', '.xlsx')) or name == META))

    def walk_disk(self):
        """Every file and folder under the project (except the _ExecDesk folder, Office lock files, our own index files) as {rel: (kind, size, mtime)}."""
        out = {}
        stack = ['']
        while stack:
            rel_dir = stack.pop()
            try:
                with os.scandir(util.longpath(self.root / rel_dir) if rel_dir else self.root) as it:
                    for e in it:
                        if self._ignored(e.name, rel_dir) or e.is_symlink():
                            continue
                        rel = (rel_dir + '/' if rel_dir else '') + e.name
                        if e.is_dir(follow_symlinks=False):
                            out[rel] = ('dir', 0, 0.0); stack.append(rel)
                        else:
                            try:
                                st = e.stat(follow_symlinks=False); out[rel] = ('file', st.st_size, st.st_mtime)
                            except OSError:
                                out[rel] = ('file', 0, 0.0)
            except OSError:
                continue
        return out

    def _by_rel(self):
        return {nk(r['disk_rel']): r['id'] for r in self.db.execute('select id, disk_rel from items where disk_rel is not null')}

    def unregistered(self):
        reg = self._by_rel()
        return [{'path': rel, 'kind': k, 'size': s, 'mtime': m} for rel, (k, s, m) in sorted(self.walk_disk().items()) if nk(rel) not in reg]

    # ------------------------------------------------------------------ adopting what is on disk into the register
    def _insert_found(self, rel, kind, code='', title=None, size=None, mtime=None):
        by = self._by_rel()
        parent = by.get(nk('/'.join(rel.split('/')[:-1]))) if '/' in rel else None
        name = rel.split('/')[-1]
        stem, ext = os.path.splitext(name) if kind == 'file' else (name, '')
        if not code:
            m = CODE_RE.match(stem)
            if m:
                code, stem = m.group(1), m.group(2)                      # the disk already describes itself: "A-001 - title"
        if title:
            stem = title
        if code and self._code_taken(code):
            if title is None:
                stem = name if kind == 'dir' else os.path.splitext(name)[0]
            code = ''
        i = uuid.uuid4().hex
        now = util.now_utc()
        digest = self._sha256(self.root / rel) if kind == 'file' else ''
        self.db.execute('insert into items(id,parent_id,kind,code,title,ext,disk_rel,size,mtime,content_hash,created,updated) values(?,?,?,?,?,?,?,?,?,?,?,?)', (i, parent, kind, code, stem, ext, rel, size, mtime, digest, now, now))
        self.db.commit()
        self._reindex(i)
        self._operation_log('register_on_disk', self._all().get(i), '', rel, 'registered')
        return i

    def adopt(self, rel, code='', title=None, recursive=False):
        rel = rel.replace('\\', '/').strip('/')
        ap = self.root / rel
        if not rel or not ap.exists() or rel.split('/')[0] == META:
            raise ValueError('مسیر وجود ندارد')
        parts = rel.split('/')
        for k in range(1, len(parts)):                                    # parents must be registered first
            if nk('/'.join(parts[:k])) not in self._by_rel():
                self._insert_found('/'.join(parts[:k]), 'dir')
        kind = 'dir' if ap.is_dir() else 'file'
        st = ap.stat() if kind == 'file' else None
        i = self._by_rel().get(nk(rel)) or self._insert_found(rel, kind, code, title, st.st_size if st else None, st.st_mtime if st else None)
        if code and self._by_rel().get(nk(rel)) == i:
            self.edit(i, 'code', code, _noapply=True)
        if recursive and kind == 'dir':
            for r, (k, s, m) in sorted(self.walk_disk().items(), key=lambda x: x[0].count('/')):
                if (r.startswith(rel + '/')) and nk(r) not in self._by_rel():
                    self._insert_found(r, k, size=s or None, mtime=m or None)
        self._after()
        return i

    def adopt_all(self):
        n = 0
        for u in sorted(self.unregistered(), key=lambda x: x['path'].count('/')):
            if nk(u['path']) not in self._by_rel():
                self._insert_found(u['path'], u['kind'], size=u['size'] or None, mtime=u['mtime'] or None); n += 1
        return n

    # ------------------------------------------------------------------ where did it go?
    def suggest_relink(self, i):
        it = self._all().get(i)
        if not it:
            raise ValueError('ردیف پیدا نشد')
        cands = [u for u in self.unregistered() if u['kind'] == it['kind']]
        out = []
        old_name = (it['disk_rel'] or '').split('/')[-1]
        old_kids = {r['title'].lower() for r in self.db.execute('select title from items where parent_id=?', (i,))} | {(r['disk_rel'] or '').split('/')[-1].lower() for r in self.db.execute('select disk_rel from items where parent_id=?', (i,))}
        for u in cands:
            name = u['path'].split('/')[-1]
            why, level = None, None
            if it['kind'] == 'file' and it['size'] is not None and it['mtime'] is not None and u['size'] == it['size'] and abs(u['mtime'] - it['mtime']) < 2:
                why, level = 'همان حجم و زمان ویرایش (جابه‌جا یا تغییر نام شده)', 'strong'
            elif it['code'] and name.startswith(it['code'] + ' - '):
                why, level = 'همان کد در نام', 'strong'
            elif it['kind'] == 'file' and it.get('content_hash') and u['size'] == it['size']:
                try:
                    if it['content_hash'] == self._sha256(self.root / u['path']):
                        why, level = 'محتوای فایل یکسان است (SHA-256)', 'strong'
                except OSError:
                    pass
            elif old_name and name.lower() == old_name.lower():
                why, level = 'همان نام', 'likely'
            elif it['kind'] == 'dir' and old_kids:
                try:
                    kids = {k.lower() for k in os.listdir(self.root / u['path'])}
                except OSError:
                    kids = set()
                share = len(old_kids & kids) / len(old_kids)
                if share >= 0.5:
                    why, level = f'{int(share * 100)}٪ از محتوا همنام است', 'strong' if share >= 0.8 else 'likely'
            if why:
                out.append({'path': u['path'], 'level': level, 'reason': why})
        out.sort(key=lambda x: {'strong': 0, 'likely': 1, 'possible': 2}[x['level']])
        return out[:10]

    def _normalize_relink_path(self, supplied):
        """Accept either a project-relative path or a copied absolute path inside the project."""
        raw = str(supplied or '').strip().strip('\"').strip("'").strip()
        if not raw:
            raise ValueError('مسیر خالی است')
        # Resolve absolute paths before converting to the database's canonical relative form.
        candidate = os.path.expandvars(os.path.expanduser(raw))
        root_abs = os.path.abspath(str(self.root))
        if os.path.isabs(candidate):
            target_abs = os.path.abspath(candidate)
            try:
                if os.path.commonpath([os.path.normcase(root_abs), os.path.normcase(target_abs)]) != os.path.normcase(root_abs):
                    raise ValueError('مسیر انتخابی خارج از پوشه پروژه است')
                rel = os.path.relpath(target_abs, root_abs)
            except ValueError:
                raise ValueError('درایو مسیر با درایو پروژه یکسان نیست یا مسیر خارج از پروژه است')
        else:
            rel = candidate
        rel = rel.replace('\\', '/').replace('\\', '/').strip('/')
        parts = rel.split('/') if rel else []
        if not parts or any(x in ('', '.', '..') for x in parts):
            raise ValueError('مسیر نسبی معتبر نیست')
        if any(':' in x for x in parts):
            raise ValueError('کاراکتر «:» در نام پوشه یا فایل مجاز نیست؛ مسیر کامل ویندوز را بدون تغییر وارد کنید تا به مسیر نسبی تبدیل شود')
        if parts[0].casefold() == META.casefold():
            raise ValueError('پوشه داخلی برنامه قابل اتصال به‌عنوان فایل پروژه نیست')
        return '/'.join(parts)

    def relink(self, i, rel):
        """Attach an existing identity to its actual disk path without forcing the file back to its former name/path."""
        rel = self._normalize_relink_path(rel)
        it = self._all().get(i)
        if not it:
            raise ValueError('ردیف پیدا نشد')
        target = self.root / rel
        if not os.path.lexists(target) or rel.split('/')[0] == META:
            raise ValueError('مسیر وجود ندارد')
        other = self._by_rel().get(nk(rel))
        if other and other != i:
            raise ValueError('این مسیر قبلاً به ردیف دیگری وصل است')
        if target.is_dir() != (it['kind'] == 'dir'):
            raise ValueError('نوع (فایل/پوشه) با مسیر انتخابی یکی نیست')

        parent_rel = '/'.join(rel.split('/')[:-1])
        # Register any new parent folders from top to bottom so the moved item has a real parent identity.
        if parent_rel:
            parts = parent_rel.split('/')
            for k in range(1, len(parts) + 1):
                partial = '/'.join(parts[:k])
                if nk(partial) not in self._by_rel():
                    if not (self.root / partial).is_dir():
                        raise ValueError('پوشه والد مسیر جدید پیدا نشد: ' + partial)
                    self._insert_found(partial, 'dir')
        new_parent = self._by_rel().get(nk(parent_rel)) if parent_rel else None
        its = self._all()
        if new_parent and self._is_desc(i, new_parent, its):
            raise ValueError('انتقال به داخل زیرشاخه خود مورد مجاز نیست')

        name = rel.split('/')[-1]
        if it['kind'] == 'file':
            stem, ext = os.path.splitext(name)
            new_ext = ext
        else:
            stem, new_ext = name, ''
        # Preserve the register's title/code as semantic metadata. disk_name records the accepted external basename.
        expected_leaf = exp_name(it)
        disk_name = '' if nk(name) == nk(expected_leaf) else name
        old = it.get('disk_rel') or ''
        if old:
            self._reroot_db(old, rel)
        self.db.execute('update items set disk_rel=?, parent_id=?, disk_name=?, ext=?, size=?, mtime=?, content_hash=?, updated=? where id=?',
                        (rel, new_parent, disk_name, new_ext, target.stat().st_size if it['kind'] == 'file' else None,
                         target.stat().st_mtime if it['kind'] == 'file' else None,
                         self._sha256(target) if it['kind'] == 'file' else '', util.now_utc(), i))
        self.db.commit()
        self._log_edit(i, 'disk_rel', old, rel)
        self._operation_log('relink', it, old, rel, 'relinked_and_accepted')
        self._after()

    # ------------------------------------------------------------------ what changed since I last looked
    def scan(self):
        """Compares the disk with the register and with the previous scan. The very first scan is a silent baseline."""
        started = util.now_utc()
        disk = self.walk_disk()
        reg = {r['id']: r for r in self.db.execute("select * from items where disk_rel is not null and status='active'")}
        prev_scan = self.db.execute('select count(*) from scans').fetchone()[0]
        baseline = prev_scan == 0
        seen_before = {r[0] for r in self.db.execute('select rel from seen')}
        prev_missing = set(json.loads(self.get('missing_ids', '[]')))
        diskn = {nk(r): (r, v) for r, v in disk.items()}
        events, missing_now = [], set()
        for i, it in reg.items():
            hit = diskn.get(nk(it['disk_rel']))
            if not hit:
                missing_now.add(i)
                if i not in prev_missing:
                    events.append(('missing', i, it['disk_rel']))
                continue
            kind, size, mtime = hit[1]
            digest = self._sha256(self.root / it['disk_rel']) if kind == 'file' else ''
            if i in prev_missing:
                events.append(('reappeared', i, it['disk_rel']))
            if it['kind'] == 'file' and it['size'] is not None and (size != it['size'] or abs((it['mtime'] or 0) - mtime) > 2 or (it['content_hash'] and digest != it['content_hash'])):
                events.append(('modified', i, it['disk_rel']))
            self.db.execute('update items set size=?, mtime=?, content_hash=? where id=?', (size if kind == 'file' else None, mtime if kind == 'file' else None, digest, i))
        regn = {nk(it['disk_rel']) for it in reg.values()}
        unreg_now = {rel for rel in disk if nk(rel) not in regn}
        for rel in sorted(unreg_now - seen_before):
            events.append(('new', None, rel))
        self.db.execute('delete from seen')
        self.db.executemany('insert into seen(rel) values(?)', [(r,) for r in unreg_now])
        self.set('missing_ids', json.dumps(sorted(missing_now)))
        cur = self.db.execute('insert into scans(started, finished, n_new, n_missing, n_modified, baseline) values(?,?,?,?,?,?)',
                              (started, util.now_utc(), sum(1 for e in events if e[0] == 'new'), len(missing_now), sum(1 for e in events if e[0] == 'modified'), int(baseline)))
        sid = cur.lastrowid
        for k, i, rel in events:
            self.db.execute('insert into changes(scan_id,ts,kind,item_id,rel,seen) values(?,?,?,?,?,?)', (sid, started, k, i, rel, 1 if baseline else 0))
        self.db.commit()
        self._operation_log('scan', None, '', '', f'{len(disk)} disk entries; {len(unreg_now)} unregistered; {len(missing_now)} missing')
        return {'scan': sid, 'baseline': baseline, 'files': len(disk), 'unregistered': len(unreg_now), 'missing': len(missing_now), 'new_events': 0 if baseline else len(events)}

    def missing_items(self):
        """Current unresolved missing identities, independent of whether their event log was acknowledged."""
        out = []
        for it in self.db.execute("select id, code, title, ext, disk_rel, kind from items where status='active' and disk_rel is not null"):
            if not os.path.lexists(self.root / it['disk_rel']):
                out.append({'item_id': it['id'], 'name': ((it['code'] + ' ') if it['code'] else '') + it['title'] + (it['ext'] or ''), 'rel': it['disk_rel'], 'kind': it['kind']})
        return out

    def changes_feed(self, limit=100):
        names = {r['id']: r for r in self.db.execute('select id, code, title, ext, disk_rel from items')}
        out = {'new': [], 'missing': [], 'modified': [], 'reappeared': []}
        counts = {k: 0 for k in out}
        for r in self.db.execute('select * from changes where seen=0 order by id desc'):
            counts[r['kind']] += 1
            if len(out[r['kind']]) < limit:
                it = names.get(r['item_id'])
                out[r['kind']].append({'change': r['id'], 'ts': r['ts'], 'item_id': r['item_id'], 'rel': r['rel'], 'name': ((it['code'] + ' ') if it and it['code'] else '') + (it['title'] + (it['ext'] or '') if it else r['rel'].split('/')[-1])})
        last = self.db.execute('select * from scans order by id desc limit 1').fetchone()
        return {'counts': counts, 'total': sum(counts.values()), 'items': out, 'last_scan': dict(last) if last else None}

    def ack_changes(self):
        self.db.execute('update changes set seen=1 where seen=0'); self.db.commit()
