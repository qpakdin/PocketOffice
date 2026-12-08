"""The project database: <project>/_ExecDesk/project.db. Versioned (PRAGMA user_version). Understands ExecDesk 2 databases and upgrades them in place
(after making a copy). The database is the register; the disk observations are `disk_rel`, `size`, `mtime`, `content_hash` and the accepted physical basename `disk_name`."""
import os, re, shutil, sqlite3, time
from pathlib import Path

LATEST = 7

V3 = """
CREATE TABLE IF NOT EXISTS items(
  id TEXT PRIMARY KEY, parent_id TEXT, kind TEXT NOT NULL CHECK(kind IN ('dir','file')), code TEXT DEFAULT '', title TEXT NOT NULL,
  ext TEXT DEFAULT '', prefix TEXT DEFAULT '', mark TEXT DEFAULT '', disk_rel TEXT, status TEXT DEFAULT 'active' CHECK(status IN ('active','trashed')),
  size INTEGER, mtime REAL, content_hash TEXT DEFAULT '', disk_name TEXT DEFAULT '', created TEXT, updated TEXT);
CREATE INDEX IF NOT EXISTS ix_items_parent ON items(parent_id);
CREATE INDEX IF NOT EXISTS ix_items_code ON items(code);
CREATE TABLE IF NOT EXISTS notes(
  id INTEGER PRIMARY KEY, entity TEXT NOT NULL CHECK(entity IN ('item','dossier')), entity_id TEXT NOT NULL,
  type TEXT NOT NULL DEFAULT 'note', title TEXT DEFAULT '', body TEXT NOT NULL, pinned INTEGER DEFAULT 0, created TEXT, archived TEXT);
CREATE INDEX IF NOT EXISTS ix_notes_entity ON notes(entity, entity_id);
CREATE TABLE IF NOT EXISTS reminders(
  id INTEGER PRIMARY KEY, entity TEXT NOT NULL CHECK(entity IN ('item','dossier')), entity_id TEXT NOT NULL, title TEXT NOT NULL, text TEXT DEFAULT '',
  due TEXT NOT NULL, repeat TEXT DEFAULT '', status TEXT NOT NULL DEFAULT 'pending' CHECK(status IN ('pending','snoozed','done','dismissed')),
  snoozed_until TEXT, created TEXT, closed TEXT);
CREATE INDEX IF NOT EXISTS ix_rem_due ON reminders(status, due);
CREATE TABLE IF NOT EXISTS tags(id INTEGER PRIMARY KEY, name TEXT NOT NULL UNIQUE COLLATE NOCASE);
CREATE TABLE IF NOT EXISTS item_tags(item_id TEXT NOT NULL, tag_id INTEGER NOT NULL, PRIMARY KEY(item_id, tag_id));
CREATE TABLE IF NOT EXISTS refs(id INTEGER PRIMARY KEY, item_id TEXT NOT NULL, kind TEXT NOT NULL, value TEXT NOT NULL);
CREATE INDEX IF NOT EXISTS ix_refs_item ON refs(item_id);
CREATE TABLE IF NOT EXISTS dossiers(
  id TEXT PRIMARY KEY, title TEXT NOT NULL, kind TEXT DEFAULT 'اجرایی', status TEXT DEFAULT 'active', due TEXT DEFAULT '', pinned INTEGER DEFAULT 0, note TEXT DEFAULT '', created TEXT, code TEXT DEFAULT '');
CREATE TABLE IF NOT EXISTS dossier_items(dossier_id TEXT, item_id TEXT, role TEXT DEFAULT '', PRIMARY KEY(dossier_id, item_id));
CREATE TABLE IF NOT EXISTS dossier_log(id INTEGER PRIMARY KEY, dossier_id TEXT, ts TEXT, text TEXT);
CREATE TABLE IF NOT EXISTS journal(id INTEGER PRIMARY KEY, batch TEXT, ts TEXT, item_id TEXT, op TEXT, src TEXT, dst TEXT, undone INTEGER DEFAULT 0, state TEXT DEFAULT 'done', err TEXT);
CREATE TABLE IF NOT EXISTS edits(id INTEGER PRIMARY KEY, ts TEXT, item_id TEXT, field TEXT, old TEXT, new TEXT, reverted INTEGER DEFAULT 0);
CREATE TABLE IF NOT EXISTS scans(id INTEGER PRIMARY KEY, started TEXT, finished TEXT, n_new INTEGER DEFAULT 0, n_missing INTEGER DEFAULT 0, n_modified INTEGER DEFAULT 0, baseline INTEGER DEFAULT 0);
CREATE TABLE IF NOT EXISTS changes(id INTEGER PRIMARY KEY, scan_id INTEGER, ts TEXT, kind TEXT NOT NULL, item_id TEXT, rel TEXT, seen INTEGER DEFAULT 0);
CREATE INDEX IF NOT EXISTS ix_changes_seen ON changes(seen);
CREATE TABLE IF NOT EXISTS seen(rel TEXT PRIMARY KEY);
CREATE TABLE IF NOT EXISTS meta(k TEXT PRIMARY KEY, v TEXT);
CREATE VIRTUAL TABLE IF NOT EXISTS search USING fts5(item_id UNINDEXED, code, title, tags, notes, refs, path, tokenize='unicode61 remove_diacritics 2');
"""


def _cols(db, table):
    return [r[1] for r in db.execute(f'pragma table_info({table})')]


def _tables(db):
    return {r[0] for r in db.execute("select name from sqlite_master where type='table'")}


def open_db(meta_dir: Path):
    """Opens (creating or upgrading) the project database and returns (connection, notes) where notes lists what was upgraded."""
    meta_dir.mkdir(parents=True, exist_ok=True)
    path = meta_dir / 'project.db'
    existed = path.exists()
    db = sqlite3.connect(str(path), check_same_thread=False)
    db.row_factory = sqlite3.Row
    db.execute('pragma foreign_keys=ON')
    notes = []
    ver = db.execute('pragma user_version').fetchone()[0]
    if ver > LATEST:
        raise ValueError('این پروژه با نسخه‌ی جدیدتری از ExecDesk ساخته شده است')
    if existed and ver < LATEST and 'items' in _tables(db):
        bdir = meta_dir / 'backups'
        bdir.mkdir(exist_ok=True)
        db.commit()
        shutil.copy2(path, bdir / f'before-upgrade-{time.strftime("%Y%m%d-%H%M%S")}.db')
        notes.append('پایگاه‌داده از نسخه‌ی قبلی ارتقا یافت؛ نسخه‌ی پشتیبان در _ExecDesk/backups ساخته شد')
        if ver < 3:
            _upgrade_from_v2(db)
        if 'content_hash' not in _cols(db, 'items'):
            db.execute("alter table items add column content_hash TEXT DEFAULT ''")
        if 'disk_name' not in _cols(db, 'items'):
            db.execute("alter table items add column disk_name TEXT DEFAULT ''")
        if 'registered' not in _cols(db, 'items'):
            db.execute("alter table items add column registered TEXT DEFAULT ''")
    elif ver < LATEST:
        db.executescript(V3)
    if 'items' in _tables(db) and 'registered' not in _cols(db, 'items'):
        db.execute("alter table items add column registered TEXT DEFAULT ''")
    if ver < 6:
        db.execute("""CREATE TABLE IF NOT EXISTS document_links(
          id INTEGER PRIMARY KEY, source_item_id TEXT NOT NULL, target_type TEXT NOT NULL CHECK(target_type IN ('item','dossier')),
          target_id TEXT NOT NULL, relation_type TEXT NOT NULL CHECK(relation_type IN ('attachment','chain','reference')),
          created TEXT, UNIQUE(source_item_id,target_type,target_id,relation_type))""")
        db.execute('CREATE INDEX IF NOT EXISTS ix_document_links_source ON document_links(source_item_id, relation_type)')
        db.execute('CREATE INDEX IF NOT EXISTS ix_document_links_target ON document_links(target_type, target_id, relation_type)')
        if 'dossier_items' in _tables(db):
            db.execute("INSERT OR IGNORE INTO document_links(source_item_id,target_type,target_id,relation_type,created) SELECT item_id,'dossier',dossier_id,'attachment',datetime('now') FROM dossier_items")
        if existed and ver > 0:
            notes.append('ساختار ارتباطات سند (پیوست، زنجیره، ارجاع) افزوده شد؛ پیوست‌های قبلی حفظ شدند')
    else:
        db.execute("""CREATE TABLE IF NOT EXISTS document_links(
          id INTEGER PRIMARY KEY, source_item_id TEXT NOT NULL, target_type TEXT NOT NULL CHECK(target_type IN ('item','dossier')),
          target_id TEXT NOT NULL, relation_type TEXT NOT NULL CHECK(relation_type IN ('attachment','chain','reference')),
          created TEXT, UNIQUE(source_item_id,target_type,target_id,relation_type))""")
        db.execute('CREATE INDEX IF NOT EXISTS ix_document_links_source ON document_links(source_item_id, relation_type)')
        db.execute('CREATE INDEX IF NOT EXISTS ix_document_links_target ON document_links(target_type, target_id, relation_type)')
    if ver < 7:
        db.executescript("""
        CREATE TABLE IF NOT EXISTS bulk_replace_batches(id TEXT PRIMARY KEY, created TEXT, find_text TEXT, replacement TEXT, mode TEXT, fields_json TEXT, status TEXT, change_count INTEGER, applied TEXT, applied_count INTEGER, undone TEXT);
        CREATE TABLE IF NOT EXISTS bulk_replace_changes(id INTEGER PRIMARY KEY, batch_id TEXT NOT NULL, field TEXT NOT NULL, table_name TEXT NOT NULL, row_id TEXT NOT NULL, owner_id TEXT DEFAULT '', before_text TEXT, after_text TEXT, blocked TEXT DEFAULT '', applied INTEGER DEFAULT 0, before_disk_name TEXT);
        CREATE INDEX IF NOT EXISTS ix_bulk_replace_batch ON bulk_replace_changes(batch_id);
        CREATE TABLE IF NOT EXISTS external_links(
          id INTEGER PRIMARY KEY, source_item_id TEXT NOT NULL, target_project_id TEXT NOT NULL,
          target_item_id TEXT NOT NULL, target_label TEXT DEFAULT '', relation_type TEXT NOT NULL CHECK(relation_type IN ('attachment','chain','reference')),
          created TEXT, UNIQUE(source_item_id,target_project_id,target_item_id,relation_type));
        CREATE INDEX IF NOT EXISTS ix_external_links_source ON external_links(source_item_id, relation_type);
        CREATE INDEX IF NOT EXISTS ix_external_links_project ON external_links(target_project_id, target_item_id);
        """)
        import uuid
        db.execute("insert or ignore into meta(k,v) values('project_id',?)", (uuid.uuid4().hex,))
        db.execute("insert or ignore into meta(k,v) values('workspace_id','')")
        if existed and ver > 0:
            notes.append('شناسه پایدار پروژه و زیرساخت عملیات جایگزینی گروهی افزوده شد')
    db.execute("insert or ignore into meta(k,v) values('project_id',?)", (__import__('uuid').uuid4().hex,))
    db.execute("insert or ignore into meta(k,v) values('workspace_id','')")
    db.execute(f'pragma user_version={LATEST}')
    db.commit()
    return db, notes


def _upgrade_from_v2(db):
    """ExecDesk 2: items(note, tags csv), reminders(item_id, due, text, done), dossiers... -> v3 tables; nothing is dropped from the old data."""
    cols = _cols(db, 'items')
    old_rem = []
    if 'reminders' in _tables(db) and 'entity' not in _cols(db, 'reminders'):
        old_rem = [dict(r) for r in db.execute('select * from reminders')]
        db.execute('alter table reminders rename to reminders_v2')
    notes_csv = [dict(r) for r in db.execute('select id, note, tags from items')] if 'note' in cols else []
    for c, d in (('mark', "TEXT DEFAULT ''"), ('size', 'INTEGER'), ('mtime', 'REAL'), ('updated', 'TEXT')):
        if c not in cols:
            db.execute(f'alter table items add column {c} {d}')
    if 'journal' in _tables(db):
        for c, d in (('state', "TEXT DEFAULT 'done'"), ('err', 'TEXT')):
            if c not in _cols(db, 'journal'):
                db.execute(f'alter table journal add column {c} {d}')
    db.executescript(V3)
    if 'code' not in _cols(db, 'dossiers'):
        db.execute("alter table dossiers add column code TEXT DEFAULT ''")
    now = time.strftime('%Y-%m-%dT%H:%M:%SZ', time.gmtime())
    for r in notes_csv:
        if (r['note'] or '').strip():
            db.execute("insert into notes(entity,entity_id,type,body,created) values('item',?,'note',?,?)", (r['id'], r['note'], now))
        for t in [x.strip() for x in re.split(r'[,،;]', r['tags'] or '') if x.strip()]:
            db.execute('insert or ignore into tags(name) values(?)', (t,))
            db.execute('insert or ignore into item_tags select ?, id from tags where name=?', (r['id'], t))
    for r in old_rem:
        due = r['due'] or ''
        due = due if re.fullmatch(r'\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ', due) else (due[:10] + 'T08:00:00Z' if re.match(r'\d{4}-\d\d-\d\d', due) else now)
        db.execute("insert into reminders(entity,entity_id,title,text,due,status,created,closed) values('item',?,?,?,?,?,?,?)",
                   (r['item_id'], (r['text'] or 'یادآوری')[:200], r['text'] or '', due, 'done' if r['done'] else 'pending', now, now if r['done'] else None))
