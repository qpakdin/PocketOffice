import os, sys, json, tempfile, threading, unittest, urllib.request, urllib.error
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
os.environ['EXECDESK_NO_OPEN'] = '1'
import server


def call(port, path, data=None, token=None, host=None, origin=None, ctype='application/json', method=None):
    h = {'Content-Type': ctype}
    if token: h['X-ExecDesk-Token'] = token
    if host: h['Host'] = host
    if origin: h['Origin'] = origin
    r = urllib.request.Request(f'http://127.0.0.1:{port}{path}', json.dumps(data or {}).encode() if data is not None or method == 'POST' else None, h, method=method)
    try:
        with urllib.request.urlopen(r) as x:
            return x.status, x.read()
    except urllib.error.HTTPError as e:
        return e.code, e.read()


class T(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.root = Path(tempfile.mkdtemp()); (cls.root / 'a').mkdir(); (cls.root / 'a' / 'f.txt').write_text('x')
        cls.srv = server.make_server(18686); cls.port = server.S['port']; cls.tok = server.S['token']
        threading.Thread(target=cls.srv.serve_forever, daemon=True).start()

    @classmethod
    def tearDownClass(cls):
        cls.srv.shutdown()

    def post(self, name, d=None, **kw):
        kw.setdefault('token', self.tok)
        s, b = call(self.port, '/api/' + name, d or {}, method='POST', **kw)
        return s, json.loads(b)

    def test_security_gates(self):
        self.assertEqual(self.post('state', token='wrong')[0], 403)                          # no/old token
        self.assertEqual(self.post('state', token='')[0], 403)
        self.assertEqual(self.post('state', host='evil.example:80')[0], 403)                 # DNS rebinding
        self.assertEqual(self.post('state', origin='http://evil.example')[0], 403)           # CSRF
        self.assertEqual(self.post('state', ctype='text/plain')[0], 415)                     # simple-form POST
        self.assertEqual(self.post('nope')[0], 404)
        self.assertEqual(call(self.port, '/export/index', host='evil.example:80')[0], 403)
        self.assertEqual(call(self.port, '/export/index?t=bad')[0], 403)
        self.assertEqual(self.post('state')[0], 200)

    def test_page_carries_token_and_full_flow_moves_a_real_file(self):
        s, b = call(self.port, '/'); self.assertEqual(s, 200); self.assertIn(self.tok, b.decode())
        server.S['p'] = None
        self.assertEqual(self.post('rows')[0], 400)                                          # no project open yet -> clear error
        self.assertEqual(self.post('open', {'root': str(self.root)})[0], 200)
        self.post('adopt_all')
        rows = self.post('rows')[1]['data']; f = next(r['id'] for r in rows if r['title'] == 'f')
        self.assertEqual(self.post('edit', {'id': f, 'field': 'code', 'value': 'A-001'})[0], 200)
        self.assertTrue((self.root / 'a' / 'f.txt').exists())                                # not applied yet
        self.assertEqual(self.post('plan')[1]['data']['ops'][0]['op'], 'move')
        self.assertEqual(self.post('apply')[1]['data']['done'], 1)
        self.assertTrue((self.root / 'a' / 'A-001 - f.txt').exists())
        self.assertEqual(self.post('undo')[1]['data']['undone'], 1)
        self.assertTrue((self.root / 'a' / 'f.txt').exists())
        s, b = call(self.port, f'/export/board?mode=tree&t={self.tok}'); self.assertEqual(s, 200); self.assertIn('f.txt', b.decode())
        self.assertEqual(self.post('edit', {'id': f, 'field': 'code', 'value': ''})[0], 200)
        self.assertEqual(self.post('import_index', {'path': str(self.root / 'nope.xlsx')})[0], 400)       # clear message, not a crash
        self.assertEqual(self.post('edit', {'id': 'zzz', 'field': 'code', 'value': 'x'})[0], 400)

    def test_backup_can_be_restored_through_api_and_creates_safety_copy(self):
        self.post('open', {'root': str(self.root)})
        self.post('adopt_all')
        rows = self.post('rows')[1]['data']; f = next(r['id'] for r in rows if r['title'] == 'f')
        status, backup = self.post('backup', {'label': 'restore-test'})
        self.assertEqual(status, 200)
        name = Path(backup['data']).name
        self.post('edit', {'id': f, 'field': 'title', 'value': 'changed'})
        self.assertEqual(next(r for r in self.post('rows')[1]['data'] if r['id'] == f)['title'], 'changed')
        status, restored = self.post('restore_backup', {'name': name})
        self.assertEqual(status, 200)
        self.assertEqual(next(r for r in self.post('rows')[1]['data'] if r['id'] == f)['title'], 'f')
        self.assertTrue(any(x['name'].startswith('backup-before-restore-') for x in self.post('backups')[1]['data']))

    def test_open_item_reports_and_paths_stay_inside_the_project(self):
        self.post('open', {'root': str(self.root)}); self.post('adopt_all')
        rows = self.post('rows')[1]['data']; f = next(r['id'] for r in rows if r['kind'] == 'file')
        s, b = self.post('open_item', {'id': f}); self.assertEqual(s, 200); self.assertTrue(b['data'].startswith(str(self.root.resolve())))
        self.assertEqual(self.post('open_item', {'id': 'nope'})[0], 400)
        s, b = self.post('abs_path', {'id': f}); self.assertEqual(s, 200); self.assertIn('f', b['data'])
        for kind in ('archive', 'analysis'):
            s, h = call(self.port, f'/export/report?kind={kind}&t={self.tok}'); self.assertEqual(s, 200); self.assertIn('<h1>', h.decode())
            s, x = call(self.port, f'/export/report_xlsx?kind={kind}&t={self.tok}'); self.assertEqual((s, x[:2]), (200, b'PK'))
        s, x = call(self.port, f'/export/board_xlsx?mode=tree&t={self.tok}'); self.assertEqual((s, x[:2]), (200, b'PK'))
        self.assertEqual(call(self.port, '/export/report?kind=archive')[0], 403)


if __name__ == '__main__':
    unittest.main()
