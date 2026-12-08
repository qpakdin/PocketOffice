"""Board (shelf / card / group view of the same register) and macros (saved, re-runnable operations).
A file lives in ONE physical place but can appear in many cards (tag, dossier, mark, state)."""
import html as _h
import json
import datetime
from . import util
from .knowledge import split_tags

BUILTIN_MACROS = [
    {'name': 'بدون کد', 'where': [{'field': 'code', 'op': 'empty'}], 'do': []},
    {'name': 'در انتظار هماهنگی با هارد', 'where': [{'field': 'state', 'op': '=', 'value': 'pending'}], 'do': []},
    {'name': 'نیازمند تعیین تکلیف', 'where': [{'field': 'state', 'op': '=', 'value': 'missing'}], 'do': []},
    {'name': 'یادآورهای سررسید', 'where': [{'field': 'due', 'op': 'notempty'}, {'field': 'due', 'op': '<=', 'value': '{now}'}], 'do': []},
]
MODES = {'tree': 'قفسه ← کشو ← گروه', 'tag': 'برچسب', 'dossier': 'پرونده', 'mark': 'نشانه', 'state': 'وضعیت'}


class Board:
    def board(self, mode='tree'):
        rows = self.rows()
        by = {r['id']: r for r in rows}

        def mk(r):
            return {'id': r['id'], 'code': r['code'], 'title': r['title'] + (r['ext'] or ''), 'mark': r['mark'], 'path': r['path'], 'state': r['state'], 'kind': r['kind']}
        sheets = {}

        def card(sh, title, folder=''):
            return sheets.setdefault(sh, {}).setdefault(title, {'title': title, 'folder': folder, 'groups': {}})

        def put(c, grp, r):
            c['groups'].setdefault(grp, []).append(mk(r))
        if mode == 'tree':
            for r in rows:
                if r['kind'] == 'dir' and r['depth'] == 0:
                    sheets.setdefault(r['title'], {})
                elif r['kind'] == 'dir' and r['depth'] == 1 and r['parent_id'] in by:
                    card(by[r['parent_id']]['title'], r['title'], r['path'])
            for r in rows:
                if r['kind'] != 'file':
                    continue
                chain, p = [], r['parent_id']
                while p and p in by:
                    chain.insert(0, by[p]); p = by[p]['parent_id']
                sh = chain[0]['title'] if chain else 'بدون قفسه'
                if len(chain) >= 2:
                    put(card(sh, chain[1]['title'], chain[1]['path']), ' / '.join(x['title'] for x in chain[2:]), r)
                else:
                    put(card(sh, '—', chain[0]['path'] if chain else ''), '', r)
        elif mode in ('tag', 'mark', 'state'):
            names = {'tag': 'برچسب‌ها', 'mark': 'نشانه‌ها', 'state': 'وضعیت'}
            for r in rows:
                if r['kind'] != 'file':
                    continue
                keys = (split_tags(r['tags']) or ['بدون برچسب']) if mode == 'tag' else [r['mark'] or 'بدون نشانه'] if mode == 'mark' else [r['state_fa']]
                for k in keys:
                    put(card(names[mode], k), by[r['parent_id']]['title'] if r['parent_id'] in by else '', r)
        elif mode == 'dossier':
            for d in self.dossiers():
                c = card('پرونده‌ها', d['title'])
                c['badge'] = d['bucket']
                for r in self.db.execute('select * from dossier_items where dossier_id=?', (d['id'],)):
                    if r['item_id'] in by:
                        put(c, r['role'], by[r['item_id']])
        else:
            raise ValueError('حالت نامعتبر')
        return [{'name': sh, 'cards': [{'title': c['title'], 'folder': c['folder'], 'badge': c.get('badge', ''),
                                        'groups': [{'title': g, 'rows': rs} for g, rs in c['groups'].items()]} for c in cs.values()]}
                for sh, cs in sheets.items()]

    def export_board_html(self, mode='tree', path=None):
        from pathlib import Path
        from .scan import BOARD_NAME
        e = _h.escape
        out = ['<!doctype html><html dir="rtl" lang="fa"><meta charset="utf-8"><title>ExecDesk — گزارش کارتی</title><style>',
               'body{font-family:Tahoma,sans-serif;font-size:12px}.cards{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin-bottom:14px}',
               '.c{border:1px solid #999;break-inside:avoid}.c h4{margin:0;padding:3px 6px;background:#0070C0;color:#fff;-webkit-print-color-adjust:exact;print-color-adjust:exact}',
               '.g{background:#ff0;font-weight:bold;padding:0 6px;-webkit-print-color-adjust:exact;print-color-adjust:exact}.i{display:flex;gap:6px;padding:0 6px;border-top:1px solid #eee}',
               '.i b{color:#c00;min-width:52px;font-weight:normal}.i span{flex:1}@media print{.cards{grid-template-columns:repeat(3,1fr)}}</style>']
        for s in self.board(mode):
            out.append(f'<h3>{e(s["name"])}</h3><div class="cards">')
            for c in s['cards']:
                out.append(f'<div class="c"><h4>{e(c["title"])}</h4>')
                for g in c['groups']:
                    if g['title']:
                        out.append(f'<div class="g">{e(g["title"])}</div>')
                    out += [f'<div class="i"><b>{e(r["code"])}</b><span>{e(r["title"])}</span><i>{e(r["mark"])}</i></div>' for r in g['rows']]
                out.append('</div>')
            out.append('</div>')
        p = Path(path) if path else self.root / BOARD_NAME
        p.write_text(''.join(out) + '</html>', encoding='utf-8')
        return str(p)

    # ------------------------------------------------------------------ macros: json files in _ExecDesk/macros
    def macros(self):
        out = [dict(m, builtin=True) for m in BUILTIN_MACROS]
        d = self.meta / 'macros'
        for f in sorted(d.glob('*.json')) if d.is_dir() else []:
            try:
                out.append(json.loads(f.read_text(encoding='utf-8')))
            except ValueError:
                pass
        return out

    def save_macro(self, m):
        if not (m.get('name') or '').strip():
            raise ValueError('نام ماکرو خالی است')
        d = self.meta / 'macros'
        d.mkdir(exist_ok=True)
        (d / (util.clean(m['name']) + '.json')).write_text(json.dumps({k: v for k, v in m.items() if k != 'builtin'}, ensure_ascii=False, indent=2), encoding='utf-8')

    @staticmethod
    def _mq(r, w):
        v, x = str(r.get(w['field'], '') or ''), str(w.get('value', ''))
        ops = {'=': lambda: v == x, '!=': lambda: v != x, 'contains': lambda: x.lower() in v.lower(), 'startswith': lambda: v.startswith(x),
               'empty': lambda: v == '', 'notempty': lambda: v != '', '<=': lambda: v != '' and v <= x, '>=': lambda: v != '' and v >= x,
               'in': lambda: v in [s.strip() for s in x.split(',')]}
        if w['op'] not in ops:
            raise ValueError('عملگر نامعتبر: ' + w['op'])
        return ops[w['op']]()

    def run_macro(self, name, params=None, preview=False):
        m = next((x for x in self.macros() if x['name'] == name), None)
        if not m:
            raise ValueError('ماکرو پیدا نشد')
        ctx = dict(params or {}, now=util.now_utc(), today=util.now_utc()[:10])

        def sub(v):
            if isinstance(v, str):
                for k, x in ctx.items():
                    v = v.replace('{' + k + '}', str(x))
            return v
        rows = [r for r in self.rows() if all(self._mq(r, {k: sub(v) for k, v in w.items()}) for w in m.get('where', []))]
        acts = [{k: sub(v) for k, v in a.items()} for a in m.get('do', [])]
        if preview or not acts:
            return {'matched': len(rows), 'rows': rows, 'actions': len(acts)}
        self._hold += 1
        try:
            for r in rows:
                for a in acts:
                    t = a['action']
                    if t == 'set':
                        self.edit(r['id'], a['field'], a['value'])
                    elif t == 'tag':
                        self.set_tags(r['id'], ', '.join(dict.fromkeys(self.tags_of(r['id']) + split_tags(a['value']))))
                    elif t == 'move_to':
                        tgt = next((x for x in self._all().values() if x['status'] == 'active' and x['kind'] == 'dir' and a['parent'] in (x['code'], x['title'])), None)
                        self.move(r['id'], tgt['id'] if tgt else None)
                    elif t == 'remind':
                        self.add_reminder('item', r['id'], a.get('title', 'یادآوری'), a['due'])
                    elif t == 'assign_codes' and r['kind'] == 'dir':
                        self.assign_codes(r['id'])
                    else:
                        raise ValueError('عمل نامعتبر: ' + t)
        finally:
            self._hold -= 1
        self._after()
        return {'matched': len(rows), 'rows': [], 'actions': len(acts)}
