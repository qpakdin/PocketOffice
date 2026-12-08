"""What the office keeps *about* items: typed notes, reminders with repeat/snooze, relational tags, extra reference codes (letter no., contract no.),
dossiers (پرونده) that gather items, and full-text search with Persian normalisation."""
import re, uuid
from . import util
from .util import fa

NOTE_TYPES = ('note', 'important', 'warning', 'internal', 'permanent', 'confidential')
REPEATS = ('', 'daily', 'weekly', 'monthly')
DOSSIER_STATUS = ('active', 'hold', 'done')
SPLIT = re.compile(r'[,،;؛]')


def split_tags(s):
    out, seen = [], set()
    for t in SPLIT.split(s or ''):
        t = t.strip()
        if t and t.lower() not in seen:
            seen.add(t.lower()); out.append(t)
    return out


class Knowledge:
    # ------------------------------------------------------------------ helpers
    def _entity_ok(self, entity, eid):
        if entity == 'item':
            return self.db.execute('select 1 from items where id=?', (eid,)).fetchone() is not None
        if entity == 'dossier':
            return self.db.execute('select 1 from dossiers where id=?', (eid,)).fetchone() is not None
        return False

    def _need(self, entity, eid):
        if not self._entity_ok(entity, eid):
            raise ValueError('ردیف یا پرونده پیدا نشد')

    # ------------------------------------------------------------------ notes
    def add_note(self, entity, eid, body, type='note', title='', pinned=False):
        self._need(entity, eid)
        if type not in NOTE_TYPES:
            raise ValueError('نوع یادداشت نامعتبر است')
        if not (body or '').strip():
            raise ValueError('متن یادداشت خالی است')
        cur = self.db.execute('insert into notes(entity,entity_id,type,title,body,pinned,created) values(?,?,?,?,?,?,?)',
                              (entity, eid, type, (title or '').strip(), body.strip(), int(bool(pinned)), util.now_utc()))
        self.db.commit()
        if entity == 'item':
            self._reindex(eid)
        return cur.lastrowid

    def update_note(self, nid, **f):
        r = self.db.execute('select * from notes where id=? and archived is null', (nid,)).fetchone()
        if not r:
            raise ValueError('یادداشت پیدا نشد')
        sets, vals = [], []
        for k in ('type', 'title', 'body', 'pinned'):
            if k in f:
                v = f[k]
                if k == 'type' and v not in NOTE_TYPES:
                    raise ValueError('نوع یادداشت نامعتبر است')
                if k == 'body' and not (v or '').strip():
                    raise ValueError('متن یادداشت خالی است')
                sets.append(f'{k}=?'); vals.append(int(bool(v)) if k == 'pinned' else (v or '').strip())
        if sets:
            self.db.execute(f"update notes set {', '.join(sets)} where id=?", vals + [nid]); self.db.commit()
            if r['entity'] == 'item':
                self._reindex(r['entity_id'])

    def archive_note(self, nid):
        r = self.db.execute('select * from notes where id=?', (nid,)).fetchone()
        if not r:
            raise ValueError('یادداشت پیدا نشد')
        self.db.execute('update notes set archived=? where id=?', (util.now_utc(), nid)); self.db.commit()
        if r['entity'] == 'item':
            self._reindex(r['entity_id'])

    def notes_of(self, entity, eid):
        return [dict(r) for r in self.db.execute("select * from notes where entity=? and entity_id=? and archived is null order by pinned desc, case type when 'important' then 0 when 'warning' then 1 when 'confidential' then 2 when 'permanent' then 3 when 'internal' then 4 else 5 end, id desc", (entity, eid))]

    # ------------------------------------------------------------------ reminders
    def add_reminder(self, entity, eid, title, due, text='', repeat=''):
        self._need(entity, eid)
        if not (title or '').strip():
            raise ValueError('عنوان یادآوری خالی است')
        if not util.is_iso(due):
            raise ValueError('تاریخ یادآوری نامعتبر است (قالب 2026-12-05T08:00:00Z)')
        if repeat not in REPEATS:
            raise ValueError('تکرار نامعتبر است')
        cur = self.db.execute('insert into reminders(entity,entity_id,title,text,due,repeat,created) values(?,?,?,?,?,?,?)', (entity, eid, title.strip(), text or '', due, repeat, util.now_utc()))
        self.db.commit()
        return cur.lastrowid

    def update_reminder(self, rid, **f):
        if not self.db.execute('select 1 from reminders where id=?', (rid,)).fetchone():
            raise ValueError('یادآوری پیدا نشد')
        for k, v in f.items():
            if k == 'due' and not util.is_iso(v):
                raise ValueError('تاریخ یادآوری نامعتبر است')
            if k == 'repeat' and v not in REPEATS:
                raise ValueError('تکرار نامعتبر است')
            if k == 'title' and not (v or '').strip():
                raise ValueError('عنوان یادآوری خالی است')
            if k in ('title', 'text', 'due', 'repeat'):
                self.db.execute(f'update reminders set {k}=? where id=?', (v, rid))
                if k == 'due':
                    self.db.execute("update reminders set status='pending', snoozed_until=NULL where id=?", (rid,))
        self.db.commit()

    def set_reminder(self, rid, status, until=None):
        r = self.db.execute('select * from reminders where id=?', (rid,)).fetchone()
        if not r:
            raise ValueError('یادآوری پیدا نشد')
        if status not in ('pending', 'snoozed', 'done', 'dismissed'):
            raise ValueError('وضعیت نامعتبر است')
        if status == 'snoozed' and not util.is_iso(until):
            raise ValueError('زمان تعویق نامعتبر است')
        now = util.now_utc()
        self.db.execute('update reminders set status=?, snoozed_until=?, closed=? where id=?',
                        (status, until if status == 'snoozed' else None, now if status in ('done', 'dismissed') else None, rid))
        nxt = None
        if status == 'done' and r['repeat']:                                  # a recurring reminder schedules itself
            nxt = r['due']
            for _ in range(5000):
                if nxt > now:
                    break
                nxt = util.add_days(nxt, 1 if r['repeat'] == 'daily' else 7) if r['repeat'] != 'monthly' else util.add_months(nxt, 1)
            self.db.execute('insert into reminders(entity,entity_id,title,text,due,repeat,created) values(?,?,?,?,?,?,?)', (r['entity'], r['entity_id'], r['title'], r['text'], nxt, r['repeat'], now))
        self.db.commit()
        return nxt

    def reminders_of(self, entity, eid, open_only=True):
        q = 'select * from reminders where entity=? and entity_id=?' + (" and status in ('pending','snoozed')" if open_only else '') + ' order by due'
        return [dict(r) for r in self.db.execute(q, (entity, eid))]

    def _label(self, entity, eid):
        if entity == 'item':
            r = self.db.execute('select code, title, ext from items where id=?', (eid,)).fetchone()
            return ((r['code'] + ' ') if r and r['code'] else '') + (r['title'] + (r['ext'] or '') if r else '؟')
        r = self.db.execute('select title from dossiers where id=?', (eid,)).fetchone()
        return 'پرونده: ' + (r['title'] if r else '؟')

    def notifications(self, now=None, horizon_days=7):
        now = now or util.now_utc()
        horizon = util.add_days(now, horizon_days)
        rows = [dict(r, effective=r['snoozed_until'] or r['due']) for r in self.db.execute("select * from reminders where status in ('pending','snoozed')")]
        for r in rows:
            r['label'] = self._label(r['entity'], r['entity_id'])
        rows.sort(key=lambda r: r['effective'])
        return {'now': now, 'due': [r for r in rows if r['effective'] <= now], 'upcoming': [r for r in rows if now < r['effective'] <= horizon]}

    # ------------------------------------------------------------------ tags and extra reference codes
    def set_tags(self, i, tags):
        if isinstance(tags, str):
            tags = split_tags(tags)
        self._need('item', i)
        self.db.execute('delete from item_tags where item_id=?', (i,))
        for t in split_tags('،'.join(tags)):
            self.db.execute('insert or ignore into tags(name) values(?)', (t,))
            self.db.execute('insert or ignore into item_tags select ?, id from tags where name=?', (i, t))
        self.db.commit()
        self._reindex(i)

    def tags_of(self, i):
        return [r[0] for r in self.db.execute('select t.name from item_tags it join tags t on t.id=it.tag_id where it.item_id=? order by t.name', (i,))]

    def all_tags(self):
        return [dict(r) for r in self.db.execute('select t.name, count(it.item_id) n from tags t left join item_tags it on it.tag_id=t.id group by t.id order by n desc, t.name')]

    def add_ref(self, i, kind, value):
        self._need('item', i)
        if not (kind or '').strip() or not (value or '').strip():
            raise ValueError('نوع و مقدار ارجاع لازم است')
        cur = self.db.execute('insert into refs(item_id,kind,value) values(?,?,?)', (i, kind.strip(), value.strip()))
        self.db.commit(); self._reindex(i)
        return cur.lastrowid

    def remove_ref(self, rid):
        r = self.db.execute('select item_id from refs where id=?', (rid,)).fetchone()
        if r:
            self.db.execute('delete from refs where id=?', (rid,)); self.db.commit(); self._reindex(r[0])

    def refs_of(self, i):
        return [dict(r) for r in self.db.execute('select * from refs where item_id=? order by id', (i,))]

    # ------------------------------------------------------------------ document relationships: attachment / chain / reference
    DOCUMENT_RELATIONS = {'attachment': 'پیوست', 'chain': 'زنجیره', 'reference': 'ارجاع'}

    def document_links_for_item(self, item_id):
        self._need('item', item_id)
        out = []
        q = """select l.*, i.title target_title, i.code target_code, i.ext target_ext, 'item' target_kind
                 from document_links l join items i on l.target_type='item' and i.id=l.target_id
                 where l.source_item_id=?
                 union all
                 select l.*, d.title target_title, d.code target_code, '' target_ext, 'dossier' target_kind
                 from document_links l join dossiers d on l.target_type='dossier' and d.id=l.target_id
                 where l.source_item_id=?"""
        for r in self.db.execute(q, (item_id, item_id)):
            x = dict(r); x['direction'] = 'out'; out.append(x)
        q = """select l.*, i.title source_title, i.code source_code, i.ext source_ext, 'item' source_kind
                 from document_links l join items i on i.id=l.source_item_id
                 where l.target_type='item' and l.target_id=?"""
        for r in self.db.execute(q, (item_id,)):
            x = dict(r); x['direction'] = 'in'; out.append(x)
        out.sort(key=lambda x: (x['relation_type'], x['direction'], x.get('target_title') or x.get('source_title') or ''))
        return out

    def document_link_add(self, source_item_id, target_type, target_id, relation_type):
        self._need('item', source_item_id)
        if target_type not in ('item', 'dossier') or relation_type not in self.DOCUMENT_RELATIONS:
            raise ValueError('نوع ارتباط یا مقصد نامعتبر است')
        self._need(target_type, target_id)
        if target_type == 'item' and source_item_id == target_id:
            raise ValueError('یک سند نمی‌تواند به خودش متصل شود')
        self.db.execute('insert or ignore into document_links(source_item_id,target_type,target_id,relation_type,created) values(?,?,?,?,?)',
                        (source_item_id, target_type, target_id, relation_type, util.now_utc()))
        if target_type == 'dossier' and relation_type == 'attachment':
            self.db.execute('insert or ignore into dossier_items(dossier_id,item_id,role) values(?,?,?)', (target_id, source_item_id, 'پیوست'))
            self.db.execute('insert into dossier_log(dossier_id,ts,text) values(?,?,?)', (target_id, util.now_utc(), 'پیوست: ' + self._label('item', source_item_id)))
        self.db.commit()
        self._reindex(source_item_id)
        if target_type == 'item': self._reindex(target_id)
        return True

    def document_link_remove(self, link_id):
        r = self.db.execute('select * from document_links where id=?', (link_id,)).fetchone()
        if not r: raise ValueError('ارتباط سند پیدا نشد')
        self.db.execute('delete from document_links where id=?', (link_id,))
        if r['target_type'] == 'dossier' and r['relation_type'] == 'attachment':
            self.db.execute('delete from dossier_items where dossier_id=? and item_id=?', (r['target_id'], r['source_item_id']))
        self.db.commit(); self._reindex(r['source_item_id'])
        if r['target_type'] == 'item': self._reindex(r['target_id'])

    # ------------------------------------------------------------------ search index
    def _reindex(self, i):
        self.db.execute('delete from search where item_id=?', (i,))
        it = self.db.execute('select * from items where id=?', (i,)).fetchone()
        if not it:
            self.db.commit(); return
        its = self._all()
        exp = self._expected(its)
        notes = ' '.join((r['title'] or '') + ' ' + r['body'] for r in self.db.execute("select title, body from notes where entity='item' and entity_id=? and archived is null", (i,)))
        refs = ' '.join(r['kind'] + ' ' + r['value'] for r in self.db.execute('select kind, value from refs where item_id=?', (i,)))
        refs += ' ' + (it['registered'] or '')
        relparts = []
        rel_sql = """select l.relation_type, i.title, i.code from document_links l join items i on l.target_type='item' and i.id=l.target_id where l.source_item_id=?
                    union all select l.relation_type, d.title, d.code from document_links l join dossiers d on l.target_type='dossier' and d.id=l.target_id where l.source_item_id=?
                    union all select l.relation_type, i.title, i.code from document_links l join items i on i.id=l.source_item_id where l.target_type='item' and l.target_id=?"""
        for rr in self.db.execute(rel_sql, (i, i, i)):
            relparts.extend([self.DOCUMENT_RELATIONS.get(rr['relation_type'], rr['relation_type']), rr['title'] or '', rr['code'] or ''])
        refs += ' ' + ' '.join(relparts)
        self.db.execute('insert into search(item_id,code,title,tags,notes,refs,path) values(?,?,?,?,?,?,?)',
                        (i, fa(it['code']), fa(it['title'] + (it['ext'] or '')), fa(' '.join(self.tags_of(i)) + ' ' + (it['mark'] or '')), fa(notes), fa(refs), fa(exp.get(i, ''))))
        self.db.commit()

    def reindex_all(self):
        self.db.execute('delete from search')
        for i in self._all():
            self._reindex(i)

    @staticmethod
    def _match(q):
        toks = [t for t in re.split(r'[^0-9A-Za-z\u0600-\u06FF]+', fa(q)) if t]
        return ' '.join(f'"{t}"*' for t in toks[:8])

    def search(self, q, limit=200):
        m = self._match(q)
        if not m:
            return []
        return [r[0] for r in self.db.execute('select item_id from search where search match ? order by rank limit ?', (m, limit))]

    # ------------------------------------------------------------------ dossiers (پرونده)
    def dossier_log(self, did, text):
        self.db.execute('insert into dossier_log(dossier_id,ts,text) values(?,?,?)', (did, util.now_utc(), text)); self.db.commit()

    def dossier_add(self, title, kind='اجرایی', due='', note='', pinned=0, code=''):
        if not (title or '').strip():
            raise ValueError('عنوان پرونده خالی است')
        if due and not util.is_iso(due):
            raise ValueError('سررسید نامعتبر است')
        d = uuid.uuid4().hex
        self.db.execute('insert into dossiers(id,title,kind,due,note,pinned,created,code) values(?,?,?,?,?,?,?,?)', (d, title.strip(), kind, due, note, int(bool(pinned)), util.now_utc(), code))
        self.db.commit(); self.dossier_log(d, 'پرونده ایجاد شد')
        return d

    def dossier_set(self, did, field, value):
        if field not in ('title', 'kind', 'status', 'due', 'note', 'pinned', 'code'):
            raise ValueError('فیلد نامعتبر')
        if field == 'status' and value not in DOSSIER_STATUS:
            raise ValueError('وضعیت نامعتبر')
        if field == 'due' and value and not util.is_iso(value):
            raise ValueError('سررسید نامعتبر است')
        if field == 'title' and not (value or '').strip():
            raise ValueError('عنوان پرونده خالی است')
        if not self._entity_ok('dossier', did):
            raise ValueError('پرونده پیدا نشد')
        self.db.execute(f'update dossiers set {field}=? where id=?', (int(bool(value)) if field == 'pinned' else value, did)); self.db.commit()
        if field in ('status', 'due', 'title', 'code'):
            self.dossier_log(did, f'{field} ← {value}')
        if field in ('title', 'code'):
            for x in self.db.execute("select source_item_id from document_links where target_type='dossier' and target_id=?", (did,)).fetchall():
                self._reindex(x['source_item_id'])

    def dossier_link(self, did, item_id, role=''):
        self._need('dossier', did); self._need('item', item_id)
        self.db.execute('insert or replace into dossier_items values(?,?,?)', (did, item_id, role))
        self.db.execute('insert or ignore into document_links(source_item_id,target_type,target_id,relation_type,created) values(?,?,?,?,?)', (item_id, 'dossier', did, 'attachment', util.now_utc()))
        self.db.commit(); self._reindex(item_id)
        self.dossier_log(did, 'پیوست: ' + self._label('item', item_id))

    def dossiers_for_item(self, item_id):
        self._need('item', item_id)
        return [dict(r) for r in self.db.execute('select d.id, d.title, d.code, d.status, di.role from dossier_items di join dossiers d on d.id=di.dossier_id where di.item_id=? order by d.title', (item_id,))]

    def dossier_unlink(self, did, item_id):
        self.db.execute('delete from dossier_items where dossier_id=? and item_id=?', (did, item_id))
        self.db.execute("delete from document_links where source_item_id=? and target_type='dossier' and target_id=? and relation_type='attachment'", (item_id, did))
        self.db.commit(); self._reindex(item_id)
        self.dossier_log(did, 'جداسازی: ' + self._label('item', item_id))

    def dossiers(self, now=None):
        now = now or util.now_utc()
        stale = int(self.get('stale_days', '14'))
        out = []
        for d in self.db.execute('select * from dossiers').fetchall():
            last = self.db.execute('select max(ts) m from dossier_log where dossier_id=?', (d['id'],)).fetchone()['m'] or d['created'] or now
            idle = (util.parse_iso(now) - util.parse_iso(last)).days
            n = self.db.execute('select count(*) from dossier_items where dossier_id=?', (d['id'],)).fetchone()[0]
            due = d['due'] or ''
            if d['status'] == 'done':
                b = 'done'
            elif d['status'] == 'hold':
                b = 'hold'
            elif due and due < now:
                b = 'overdue'
            elif d['pinned'] or (due and due <= util.add_days(now, 7)):
                b = 'top'
            elif idle > stale:
                b = 'stagnant'
            else:
                b = 'normal'
            out.append(dict(d, idle=idle, items=n, bucket=b))
        rank = ['overdue', 'top', 'normal', 'stagnant', 'hold', 'done']
        out.sort(key=lambda x: (rank.index(x['bucket']), x['due'] or '9999', -x['idle']))
        return out

    def dossier_open(self, did):
        d = next((x for x in self.dossiers() if x['id'] == did), None)
        if not d:
            raise ValueError('پرونده پیدا نشد')
        by = {r['id']: r for r in self.rows(trashed=False)}
        by.update({r['id']: r for r in self.rows(trashed=True)})
        items = [dict(by[r['item_id']], role=r['role']) for r in self.db.execute('select * from dossier_items where dossier_id=?', (did,)) if r['item_id'] in by]
        log = [dict(r) for r in self.db.execute('select ts,text from dossier_log where dossier_id=? order by id desc', (did,))]
        return {'dossier': d, 'items': items, 'notes': self.notes_of('dossier', did), 'reminders': self.reminders_of('dossier', did), 'log': log}

    def dossier_delete(self, did):
        """Deletes the dossier (the gathering) only - its items, notes about them and files are untouched."""
        sources = [r['source_item_id'] for r in self.db.execute("select source_item_id from document_links where target_type='dossier' and target_id=?", (did,))]
        for t in ('notes', 'reminders'):
            self.db.execute(f"delete from {t} where entity='dossier' and entity_id=?", (did,))
        self.db.execute("delete from document_links where target_type='dossier' and target_id=?", (did,))
        for t in ('dossier_items', 'dossier_log'):
            self.db.execute(f'delete from {t} where dossier_id=?', (did,))
        self.db.execute('delete from dossiers where id=?', (did,)); self.db.commit()
        for item_id in sources: self._reindex(item_id)
