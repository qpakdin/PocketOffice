"""ExecDesk local server.  python server.py [project_folder]
The API can move real files, so it is protected like a password manager would be:
  - listens on 127.0.0.1 only
  - random token per run (header X-ExecDesk-Token, or ?t= for download links), compared in constant time
  - Host must be the local address (blocks DNS-rebinding), Origin (if sent) must be us (blocks CSRF)
  - POST bodies must be JSON; one global lock (one operation at a time)"""
import sys, os, json, hmac, secrets, threading, subprocess, webbrowser
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs
from pathlib import Path
from execdesk.project import Project
from execdesk.scan import INDEX_NAME

HERE = Path(__file__).resolve().parent
LOCK = threading.Lock()
S = {'p': None, 'token': secrets.token_urlsafe(24), 'port': 8686}


def need():
    if not S['p']:
        raise ValueError('ابتدا یک پروژه (پوشه) را باز کنید')
    return S['p']


def api_open(root):
    if S['p']:
        S['p'].db.close()
    S['p'] = Project(Path(root))
    return S['p'].state()


def api_restore_backup(name):
    """Restore a verified SQLite backup atomically, retaining a pre-restore safety copy."""
    import sqlite3, shutil, tempfile
    p = need()
    name = Path(str(name or '')).name
    if not name.endswith('.db'):
        raise ValueError('نام نسخه پشتیبان معتبر نیست')
    bdir = (p.meta / 'backups').resolve()
    src = (bdir / name).resolve()
    if src.parent != bdir or not src.is_file():
        raise ValueError('نسخه پشتیبان پیدا نشد')
    check = sqlite3.connect(f'file:{src.as_posix()}?mode=ro', uri=True)
    try:
        if check.execute('pragma quick_check').fetchone()[0] != 'ok':
            raise ValueError('نسخه پشتیبان از نظر SQLite سالم نیست')
        tables = {r[0] for r in check.execute("select name from sqlite_master where type='table'")}
        if 'items' not in tables or 'meta' not in tables:
            raise ValueError('این فایل ساختار پایگاه‌داده ExecDesk را ندارد')
    finally:
        check.close()
    p.backup('before-restore')
    root = p.root
    dst = p.meta / 'project.db'
    fd, tmpname = tempfile.mkstemp(prefix='restore-', suffix='.db', dir=str(p.meta))
    os.close(fd)
    closed = False
    try:
        shutil.copy2(src, tmpname)
        test = sqlite3.connect(tmpname)
        try:
            if test.execute('pragma quick_check').fetchone()[0] != 'ok':
                raise ValueError('کپی موقت نسخه پشتیبان سالم نیست')
        finally:
            test.close()
        p.db.close(); closed = True
        os.replace(tmpname, dst)
        S['p'] = Project(root)
        return S['p'].state()
    except Exception:
        try: os.unlink(tmpname)
        except OSError: pass
        if closed:
            S['p'] = Project(root)
        raise


def api_import(d):
    p = need()
    f = Path(d.get('path') or p.root / INDEX_NAME)
    if not f.is_file():
        raise ValueError('فایل ایندکس هنوز ساخته نشده؛ ابتدا «خروجی ایندکس (Excel)» را بزنید، ویرایش کنید، سپس وارد کنید')
    return p.import_index(str(f), bool(d.get('apply')), bool(d.get('skip_errors')))


def api_open_item(d):
    """Open a registered item with the system, or show it in the file manager. Only paths of known items inside the project root."""
    p = need()
    r = next((x for x in p.rows() if x['id'] == d['id']), None) or next((x for x in p.rows(trashed=True) if x['id'] == d['id']), None)
    if not r or not r['disk']:
        raise ValueError('این مورد روی هارد نیست')
    f = (p.root / r['disk']).resolve()
    if p.root not in f.parents and f != p.root:
        raise ValueError('مسیر خارج از پروژه')
    if not f.exists():
        raise ValueError('فایل روی هارد پیدا نشد')
    if os.environ.get('EXECDESK_NO_OPEN'):
        return str(f)
    how = d.get('how', 'open')
    if sys.platform.startswith('win'):
        if how == 'reveal':
            subprocess.Popen(['explorer', '/select,', str(f)])
        else:
            os.startfile(str(f))
    elif sys.platform == 'darwin':
        subprocess.Popen(['open', '-R', str(f)] if how == 'reveal' else ['open', str(f)])
    else:
        subprocess.Popen(['xdg-open', str(f if how == 'open' else f.parent)])
    return str(f)


API = {
    'open_item': api_open_item,
    'abs_path': lambda d: str(need().root / next(r['path'] for r in need().rows() if r['id'] == d['id'])),
    'report': lambda d: need().report(d['kind'], d.get('params')),
    'report_kinds': lambda d: __import__('execdesk.reports', fromlist=['KINDS']).KINDS,
    'open': lambda d: api_open(d['root']),
    'state': lambda d: need().state() if S['p'] else {'open': False},
    'rows': lambda d: need().rows(trashed=bool(d.get('trashed'))),
    'add': lambda d: need().add(d['kind'], d['title'], d.get('parent') or None, d.get('code', ''), d.get('ext', ''), d.get('prefix', '')),
    'edit': lambda d: need().edit(d['id'], d['field'], d['value']),
    'move': lambda d: need().move(d['id'], d.get('parent') or None),
    'delete_permanently': lambda d: need().delete_permanently(d['id']),
    'accept_external_delete': lambda d: need().accept_external_delete(d['id']),
    'assign_codes': lambda d: need().assign_codes(d['id']),
    'revert_edit': lambda d: need().revert_edit(d['id']),
    'plan': lambda d: need().plan(),
    'apply': lambda d: need().apply(),
    'undo': lambda d: need().undo(d.get('batch')),
    'set_managed': lambda d: (need().set_managed(bool(d['on'])), need().state())[1],
    # knowledge
    'notes': lambda d: need().notes_of(d.get('entity', 'item'), d['id']),
    'add_note': lambda d: need().add_note(d.get('entity', 'item'), d['id'], d['body'], d.get('type', 'note'), d.get('title', ''), bool(d.get('pinned'))),
    'update_note': lambda d: need().update_note(d['id'], **d.get('fields', {})),
    'archive_note': lambda d: need().archive_note(d['id']),
    'reminders': lambda d: need().reminders_of(d.get('entity', 'item'), d['id']),
    'add_reminder': lambda d: need().add_reminder(d.get('entity', 'item'), d['id'], d['title'], d['due'], d.get('text', ''), d.get('repeat', '')),
    'update_reminder': lambda d: need().update_reminder(d['id'], **d.get('fields', {})),
    'set_reminder': lambda d: need().set_reminder(d['id'], d['status'], d.get('until')),
    'notifications': lambda d: need().notifications(),
    'tags': lambda d: need().tags_of(d['id']),
    'set_tags': lambda d: need().set_tags(d['id'], d['tags']),
    'all_tags': lambda d: need().all_tags(),
    'refs': lambda d: need().refs_of(d['id']),
    'add_ref': lambda d: need().add_ref(d['id'], d['kind'], d['value']),
    'remove_ref': lambda d: need().remove_ref(d['id']),
    'search': lambda d: need().search(d['q']),
    'replace_preview': lambda d: need().replace_preview(d.get('find'), d.get('replacement'), d.get('fields', []), d.get('mode', 'contains'), bool(d.get('case_sensitive', True)), int(d.get('limit', 300))),
    'replace_apply': lambda d: need().replace_apply(d['batch'], d.get('selected')),
    'replace_undo': lambda d: need().replace_undo(d['batch']),
    'project_identity': lambda d: need().project_identity(),
    'workspace_set': lambda d: need().set_workspace(d.get('workspace_id', '')),
    'external_links': lambda d: need().external_links_for_item(d['id']),
    'external_link_add': lambda d: need().external_link_add(d['source'],d['target_project_id'],d['target_item_id'],d.get('target_label',''),d.get('relation_type','reference')),
    'external_link_remove': lambda d: need().external_link_remove(d['id']),
    'document_links': lambda d: need().document_links_for_item(d['id']),
    'document_link_add': lambda d: need().document_link_add(d['source'], d['target_type'], d['target'], d['relation_type']),
    'document_link_remove': lambda d: need().document_link_remove(d['id']),
    # dossiers
    'dossiers': lambda d: need().dossiers(),
    'dossier_open': lambda d: need().dossier_open(d['id']),
    'dossiers_for_item': lambda d: need().dossiers_for_item(d['id']),
    'dossier_add': lambda d: need().dossier_add(d['title'], d.get('kind', 'اجرایی'), d.get('due', ''), d.get('note', ''), d.get('pinned', 0)),
    'dossier_set': lambda d: need().dossier_set(d['id'], d['field'], d['value']),
    'dossier_link': lambda d: need().dossier_link(d['id'], d['item'], d.get('role', '')),
    'dossier_unlink': lambda d: need().dossier_unlink(d['id'], d['item']),
    'dossier_log': lambda d: need().dossier_log(d['id'], d['text']),
    'dossier_delete': lambda d: need().dossier_delete(d['id']),
    # disk side
    'scan': lambda d: need().scan(),
    'changes': lambda d: need().changes_feed(),
    'missing_items': lambda d: need().missing_items(),
    'ack_changes': lambda d: need().ack_changes(),
    'operation_log': lambda d: (need().meta / 'operation-log.jsonl').read_text(encoding='utf-8').splitlines()[-500:] if (need().meta / 'operation-log.jsonl').exists() else [],
    'unregistered': lambda d: need().unregistered(),
    'adopt': lambda d: need().adopt(d['path'], d.get('code', ''), d.get('title'), bool(d.get('recursive'))),
    'adopt_all': lambda d: need().adopt_all(),
    'suggest_relink': lambda d: need().suggest_relink(d['id']),
    'relink': lambda d: need().relink(d['id'], d['path']),
    'validate': lambda d: need().validate(bool(d.get('full'))),
    'backup': lambda d: need().backup(d.get('label', '')),
    'backups': lambda d: need().backups(),
    'restore_backup': lambda d: api_restore_backup(d['name']),
    # exchange / board / macros
    'export_index': lambda d: need().export_index(),
    'import_index': lambda d: api_import(d),
    'board': lambda d: need().board(d.get('mode', 'tree')),
    'macros': lambda d: need().macros(),
    'run_macro': lambda d: need().run_macro(d['name'], d.get('params'), bool(d.get('preview'))),
    'save_macro': lambda d: need().save_macro(d['macro']),
}


class H(BaseHTTPRequestHandler):
    server_version = 'ExecDesk'

    def log_message(self, *a):
        pass

    def _out(self, code, body, ct='application/json; charset=utf-8', extra=None):
        body = body.encode('utf-8') if isinstance(body, str) else body
        self.send_response(code)
        self.send_header('Content-Type', ct); self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store'); self.send_header('X-Content-Type-Options', 'nosniff')
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers(); self.wfile.write(body)

    def _err(self, code, msg):
        self._out(code, json.dumps({'error': msg}, ensure_ascii=False))

    def _local(self):
        port = S['port']
        ok_hosts = {f'127.0.0.1:{port}', f'localhost:{port}'}
        if (self.headers.get('Host') or '') not in ok_hosts:
            return False
        o = self.headers.get('Origin')
        return not o or o in {f'http://{h}' for h in ok_hosts}

    def _authed(self, q=None):
        t = self.headers.get('X-ExecDesk-Token') or (q or {}).get('t', [''])[0]
        return hmac.compare_digest(t.encode(), S['token'].encode())

    def do_GET(self):
        u = urlparse(self.path); q = parse_qs(u.query)
        if not self._local():
            return self._err(403, 'host/origin not allowed')
        try:
            if u.path == '/':
                page = (HERE / 'web' / 'index.html').read_text(encoding='utf-8').replace('__TOKEN__', S['token'])
                return self._out(200, page, 'text/html; charset=utf-8', {'Content-Security-Policy': "default-src 'self' 'unsafe-inline'; frame-ancestors 'none'"})
            if u.path.startswith('/export/'):
                if not self._authed(q):
                    return self._err(403, 'bad token')
                with LOCK:
                    p = need(); what = u.path.split('/')[-1]
                    if what == 'index':
                        f, ct = p.export_index(), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                    elif what in ('report', 'report_xlsx'):
                        rep = p.report(q['kind'][0], json.loads(q.get('params', ['{}'])[0]))
                        if what == 'report':
                            return self._out(200, p.report_html(rep), 'text/html; charset=utf-8')
                        import tempfile
                        tmp = Path(tempfile.mkdtemp()) / 'report.xlsx'
                        f, ct = p.report_xlsx(rep, tmp), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                    elif what == 'board_xlsx':
                        f, ct = p.export_board_xlsx(q.get('mode', ['tree'])[0]), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                    elif what == 'board':
                        f, ct = p.export_board_html(q.get('mode', ['tree'])[0]), 'text/html; charset=utf-8'
                    else:
                        return self._err(404, 'unknown export')
                    return self._out(200, Path(f).read_bytes(), ct, {'Content-Disposition': "inline; filename*=UTF-8''" + Path(f).name.replace(' ', '_')})
            self._err(404, 'not found')
        except Exception as e:
            self._err(400, str(e))

    def do_POST(self):
        if not self._local():
            return self._err(403, 'host/origin not allowed')
        if not self._authed():
            return self._err(403, 'bad token')
        if 'application/json' not in (self.headers.get('Content-Type') or ''):
            return self._err(415, 'json only')
        name = urlparse(self.path).path.rsplit('/', 1)[-1]
        if name not in API:
            return self._err(404, 'unknown call')
        with LOCK:
            try:
                d = json.loads(self.rfile.read(min(int(self.headers.get('Content-Length') or 0), 5_000_000)) or b'{}')
                self._out(200, json.dumps({'data': API[name](d)}, ensure_ascii=False, default=str))
            except (ValueError, KeyError) as e:
                self._err(400, 'ورودی نامعتبر: ' + str(e) if isinstance(e, KeyError) else str(e))
            except Exception as e:
                self._err(500, f'{type(e).__name__}: {e}')


def make_server(port=8686):
    for k in range(20):
        try:
            srv = ThreadingHTTPServer(('127.0.0.1', port + k), H)
            S['port'] = port + k
            return srv
        except OSError:
            continue
    raise SystemExit('هیچ پورت آزادی پیدا نشد')


def launch(url):
    for c in (r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe', r'C:\Program Files\Microsoft\Edge\Application\msedge.exe'):
        if os.path.exists(c):
            subprocess.Popen([c, '--app=' + url]); return
    webbrowser.open(url)


if __name__ == '__main__':
    if len(sys.argv) > 1:
        api_open(sys.argv[1])
    srv = make_server()
    url = f"http://127.0.0.1:{S['port']}/"
    print('ExecDesk:', url, '(Ctrl+C برای توقف)')
    threading.Timer(0.8, lambda: launch(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
