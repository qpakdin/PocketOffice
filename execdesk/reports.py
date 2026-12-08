"""Printable reports. One structure {title, subtitle, sections[{kind: kv|table|text, ...}]} -> A4 RTL HTML or xlsx (same content)."""
import html as _h
import shutil
from . import util, xlsxlite

KINDS = {'dossier': 'گزارش پرونده (جلسه / عملیات)', 'archive': 'گزارش نهایی بایگانی', 'timesheet': 'گزارش فعالیت بین دو تاریخ',
         'filter': 'گردآوری موارد (برای جلسه)', 'analysis': 'تحلیل حجم و ساختار', 'document_links': 'گزارش ارتباطات اسناد'}


def _ext(r):
    return (r['ext'] or '').lstrip('.').lower()


class Reports:
    def report(self, kind, p=None):
        p = p or {}
        fn = {'dossier': self._r_dossier, 'archive': self._r_archive, 'timesheet': self._r_timesheet, 'filter': self._r_filter, 'analysis': self._r_analysis, 'document_links': self._r_document_links}.get(kind)
        if not fn:
            raise ValueError('نوع گزارش نامعتبر')
        rep = fn(p)
        rep['generated'] = util.jalali(util.now_utc())
        return rep

    @staticmethod
    def _items_table(rows):
        return {'kind': 'table', 'head': ['کد', 'عنوان', 'فرمت', 'مسیر', 'برچسب', 'نشانه', 'وضعیت'],
                'rows': [[r['code'], r['title'], _ext(r) or ('پوشه' if r['kind'] == 'dir' else ''), r['path'], r['tags'], r['mark'], r['state_fa']] for r in rows]}

    def _r_dossier(self, p):
        o = self.dossier_open(p['id']); d = o['dossier']
        secs = [{'kind': 'kv', 'rows': [['نوع', d['kind']], ['وضعیت', d['status']], ['موعد', util.jalali(d['due']) or '—'], ['تعداد موارد', d['items']], ['روز بدون فعالیت', d['idle']], ['یادداشت', d['note'] or '—']]},
                {'kind': 'table', 'title': 'موارد پیوست‌شده', 'head': ['کد', 'عنوان', 'مسیر', 'نقش'], 'rows': [[i['code'], i['title'], i['path'], i['role']] for i in o['items']]}]
        if o['notes']:
            secs.append({'kind': 'table', 'title': 'یادداشت‌ها', 'head': ['تاریخ', 'نوع', 'متن'], 'rows': [[util.jalali(n['created']), n['type'], n['body']] for n in o['notes']]})
        if o['reminders']:
            secs.append({'kind': 'table', 'title': 'یادآوری‌ها', 'head': ['زمان', 'عنوان'], 'rows': [[util.jalali(m['snoozed_until'] or m['due']), m['title']] for m in o['reminders']]})
        secs.append({'kind': 'table', 'title': 'پیشینه', 'head': ['زمان', 'رویداد'], 'rows': [[util.jalali(l['ts']), l['text']] for l in o['log']]})
        return {'title': d['title'], 'subtitle': 'گزارش پرونده — ' + d['kind'], 'sections': secs}

    def _r_archive(self, p):
        rows = self.rows()
        files = [r for r in rows if r['kind'] == 'file']
        return {'title': 'گزارش نهایی بایگانی', 'subtitle': str(self.root),
                'sections': [{'kind': 'kv', 'rows': [['تعداد پوشه', len(rows) - len(files)], ['تعداد فایل', len(files)], ['بدون کد', sum(1 for r in rows if not r['code'])],
                                                     ['در انتظار هماهنگی', sum(1 for r in rows if r['state'] == 'pending')], ['گم‌شده', sum(1 for r in rows if r['state'] == 'missing')]]},
                             self._items_table(rows)]}

    def _r_timesheet(self, p):
        a, b = p.get('from') or '0000', (p.get('to') or '9999-12-31T23:59:59Z')
        if len(b) == 10:
            b += 'T23:59:59Z'
        lab = lambda i: self._label('item', i)
        q = lambda sql, *x: self.db.execute(sql, x).fetchall()
        secs = [{'kind': 'table', 'title': 'جابه‌جایی و تغییر نام روی هارد', 'head': ['زمان', 'مورد', 'عملیات', 'از', 'به'],
                 'rows': [[util.jalali(r['ts']), lab(r['item_id']), r['op'], r['src'] or '', r['dst']] for r in q("select * from journal where state='done' and ts between ? and ? order by ts", a, b)]},
                {'kind': 'table', 'title': 'ویرایش‌های دفتر', 'head': ['زمان', 'مورد', 'فیلد', 'قبل', 'بعد'],
                 'rows': [[util.jalali(r['ts']), lab(r['item_id']), r['field'], r['old'], r['new']] for r in q('select * from edits where ts between ? and ? order by ts', a, b)]},
                {'kind': 'table', 'title': 'یادداشت‌ها', 'head': ['زمان', 'مورد', 'متن'],
                 'rows': [[util.jalali(r['created']), self._label(r['entity'], r['entity_id']), r['body']] for r in q('select * from notes where created between ? and ? order by created', a, b)]},
                {'kind': 'table', 'title': 'یادآوری‌های سررسید شده در بازه', 'head': ['زمان', 'مورد', 'عنوان', 'وضعیت'],
                 'rows': [[util.jalali(r['due']), self._label(r['entity'], r['entity_id']), r['title'], r['status']] for r in q('select * from reminders where due between ? and ? order by due', a, b)]},
                {'kind': 'table', 'title': 'رویدادهای پرونده‌ها', 'head': ['زمان', 'پرونده', 'رویداد'],
                 'rows': [[util.jalali(r['ts']), self._label('dossier', r['dossier_id']), r['text']] for r in q('select * from dossier_log where ts between ? and ? order by ts', a, b)]}]
        return {'title': 'گزارش فعالیت', 'subtitle': f"{util.jalali(a, False) if len(a) > 4 else 'ابتدا'} تا {util.jalali(b, False) if b.startswith('9999') is False else 'اکنون'}", 'sections': secs}

    def _r_filter(self, p):
        where = p.get('where') or []
        rows = [r for r in self.rows() if all(self._mq(r, w) for w in where)]
        return {'title': p.get('title') or 'گردآوری موارد', 'subtitle': '؛ '.join(f"{w['field']} {w['op']} {w.get('value', '')}" for w in where) or 'همه', 'sections': [self._items_table(rows)]}

    def _r_document_links(self, p):
        labels = {'attachment': 'پیوست', 'chain': 'زنجیره', 'reference': 'ارجاع'}
        rel = p.get('relation_type') or ''
        sql = """select l.relation_type, si.code source_code, si.title source_title, ti.code target_code, ti.title target_title,
                 d.code dossier_code, d.title dossier_title, l.created
                 from document_links l join items si on si.id=l.source_item_id
                 left join items ti on l.target_type='item' and ti.id=l.target_id
                 left join dossiers d on l.target_type='dossier' and d.id=l.target_id
                 order by l.relation_type, si.title"""
        rows = [r for r in self.db.execute(sql) if not rel or r['relation_type'] == rel]
        table = [[labels.get(r['relation_type'], r['relation_type']), (r['source_code'] or '') + ' ' + r['source_title'],
                  (r['target_code'] or r['dossier_code'] or '') + ' ' + (r['target_title'] or r['dossier_title'] or ''),
                  util.jalali(r['created'])] for r in rows]
        return {'title': 'گزارش ارتباطات اسناد', 'subtitle': labels.get(rel, 'همه انواع ارتباط'),
                'sections': [{'kind': 'kv', 'rows': [['تعداد ارتباط‌ها', len(table)], ['پیوست', sum(1 for r in rows if r['relation_type']=='attachment')], ['زنجیره', sum(1 for r in rows if r['relation_type']=='chain')], ['ارجاع', sum(1 for r in rows if r['relation_type']=='reference')]]},
                             {'kind': 'table', 'title': 'فهرست ارتباطات', 'head': ['نوع رابطه', 'سند مبدأ', 'سند مقصد', 'تاریخ ثبت رابطه'], 'rows': table}]}

    def _r_analysis(self, p):
        rows = self.rows()
        files = [r for r in rows if r['kind'] == 'file']
        by = {}
        for r in files:
            e = _ext(r) or '(بدون پسوند)'
            n, s = by.get(e, (0, 0)); by[e] = (n + 1, s + (r['size'] or 0))
        seen, dup = {}, []
        for r in files:
            if r['size']:
                seen.setdefault((r['size'], _ext(r)), []).append(r)
        for g in seen.values():
            if len(g) > 1:
                dup.append([', '.join(x['path'] for x in g), util.human(g[0]['size'])])
        secs = []
        try:
            du = shutil.disk_usage(self.root)
            secs.append({'kind': 'kv', 'rows': [['فضای کل دیسک', util.human(du.total)], ['آزاد', util.human(du.free)], ['مجموع حجم فایل‌های ثبت‌شده', util.human(sum(r['size'] or 0 for r in files))]]})
        except OSError:
            pass
        secs.append({'kind': 'table', 'title': 'بر اساس فرمت', 'head': ['فرمت', 'تعداد', 'حجم'], 'rows': [[e, n, util.human(s)] for e, (n, s) in sorted(by.items(), key=lambda x: -x[1][1])]})
        secs.append({'kind': 'table', 'title': '۲۰ فایل بزرگ', 'head': ['فایل', 'حجم'], 'rows': [[r['path'], util.human(r['size'])] for r in sorted(files, key=lambda r: -(r['size'] or 0))[:20] if r['size']]})
        secs.append({'kind': 'table', 'title': 'تکراری‌های احتمالی (هم‌حجم و هم‌فرمت)', 'head': ['مسیرها', 'حجم'], 'rows': dup})
        secs.append({'kind': 'text', 'text': 'حجم‌ها از آخرین «بررسی هارد» می‌آیند؛ اگر خالی‌اند ابتدا در تب «تغییرات» Scan بزنید. تکراری بودن فقط احتمال است، نه قطعی.'})
        return {'title': 'تحلیل حجم و ساختار', 'subtitle': str(self.root), 'sections': secs}

    # ---- renderers
    def report_html(self, rep):
        e = _h.escape
        o = ['<!doctype html><html dir="rtl" lang="fa"><meta charset="utf-8"><title>', e(rep['title']), '</title><style>@page{size:A4;margin:14mm}body{font-family:Tahoma,sans-serif;font-size:11px}',
             'h1{margin:0;font-size:18px}h2{font-size:13px;margin:14px 0 4px;border-bottom:1px solid #999}.s{color:#555}table{border-collapse:collapse;width:100%}',
             'th{background:#1D5B57;color:#fff;-webkit-print-color-adjust:exact;print-color-adjust:exact}td,th{border:1px solid #999;padding:2px 5px;text-align:right;vertical-align:top}</style>',
             f'<h1>{e(rep["title"])}</h1><div class="s">{e(rep["subtitle"])} — {e(rep["generated"])}</div>']
        for s in rep['sections']:
            if s.get('title'):
                o.append(f'<h2>{e(s["title"])}</h2>')
            if s['kind'] == 'kv':
                o.append('<table>' + ''.join(f'<tr><th style="width:30%">{e(str(k))}</th><td>{e(str(v))}</td></tr>' for k, v in s['rows']) + '</table>')
            elif s['kind'] == 'table':
                o.append('<table><tr>' + ''.join(f'<th>{e(h)}</th>' for h in s['head']) + '</tr>' + ''.join('<tr>' + ''.join(f'<td>{e(str(c if c is not None else ""))}</td>' for c in r) + '</tr>' for r in s['rows']) + '</table>' if s['rows'] else '<p class="s">موردی نیست.</p>')
            else:
                o.append(f'<p class="s">{e(s["text"])}</p>')
        return ''.join(o) + '</html>'

    def report_xlsx(self, rep, path):
        sheets = [('خلاصه', [[rep['title']], [rep['subtitle']], [rep['generated']]] + [[str(k), v] for s in rep['sections'] if s['kind'] == 'kv' for k, v in s['rows']])]
        for n, s in enumerate((x for x in rep['sections'] if x['kind'] == 'table'), 1):
            sheets.append(((s.get('title') or f'جدول {n}')[:28], [s['head']] + s['rows']))
        xlsxlite.write(path, sheets)
        return str(path)

    def export_board_xlsx(self, mode='tree', path=None):
        """Cards laid out 4 across (code | title | mark | gap) like the hand-made EXCEL sample, one sheet per shelf."""
        from pathlib import Path
        from .scan import BOARD_NAME
        sheets = []
        for sh in self.board(mode) or [{'name': 'خالی', 'cards': []}]:
            grid = []
            for band in range(0, len(sh['cards']), 4):
                cards = sh['cards'][band:band + 4]
                cols = []
                for c in cards:
                    col = [[c['title'], '', '🔻' if c['folder'] else '']]
                    for g in c['groups']:
                        if g['title']:
                            col.append([g['title'], '', ''])
                        col += [[r['code'], r['title'], r['mark']] for r in g['rows']]
                    cols.append(col)
                for i in range(max(len(c) for c in cols) if cols else 0):
                    row = []
                    for col in cols:
                        row += (col[i] if i < len(col) else ['', '', '']) + ['']
                    grid.append(row)
                grid.append([])
            sheets.append((sh['name'], grid or [[]]))
        out = Path(path) if path else self.root / (BOARD_NAME.replace('.html', '.xlsx'))
        xlsxlite.write(out, sheets)
        return str(out)
