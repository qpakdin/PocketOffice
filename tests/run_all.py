"""python3 tests/run_all.py  -> runs every suite incl. the UI smoke test against a real server instance."""
import subprocess, sys, tempfile, threading, os
from pathlib import Path
HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
os.environ['EXECDESK_NO_OPEN'] = '1'
bad = 0
for t in ('engine', 'knowledge', 'scan', 'xlsx', 'exchange', 'board', 'bulk', 'workspace', 'server'):
    r = subprocess.run([sys.executable, str(HERE / f'test_{t}.py')], capture_output=True, text=True)
    ok = r.returncode == 0
    bad += not ok
    print(f'{"ok  " if ok else "FAIL"} {t}: {r.stderr.strip().splitlines()[-1] if r.stderr.strip() else ""}')
    if not ok:
        print(r.stderr[-1500:])
import server
root = Path(tempfile.mkdtemp())
for f in ('shelf/drawer/x.pdf', 'shelf/drawer/y.txt', 'misc/z.doc'):
    (root / f).parent.mkdir(parents=True, exist_ok=True); (root / f).write_text(f)
srv = server.make_server(18800); threading.Thread(target=srv.serve_forever, daemon=True).start()
try:
    r = subprocess.run(['node', str(HERE / 'ui_smoke.js'), str(server.S['port']), server.S['token'], str(root)], capture_output=True, text=True, timeout=120)
    n_ok, n_fail = r.stdout.count('ok  '), r.stdout.count('FAIL') + r.stdout.count('EXC')
    print(f'{"ok  " if r.returncode == 0 and not n_fail else "FAIL"} ui_smoke: {n_ok} checks')
    if r.returncode or n_fail:
        bad += 1; print(r.stdout[-1500:], r.stderr[-800:])
except FileNotFoundError:
    print('skip ui_smoke (node not installed)')
sys.exit(bad)
