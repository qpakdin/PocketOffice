"""Excel files without any library: a writer (RTL sheets, bold frozen header, README-friendly) and a reader for files saved by Excel/LibreOffice
(shared strings, inline strings, numbers). Only the Python standard library."""
import re, zipfile
from xml.sax.saxutils import escape

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ILLEGAL = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f]')


def _col(c):
    s = ''
    c += 1
    while c:
        c, r = divmod(c - 1, 26); s = chr(65 + r) + s
    return s


def _sheet_name(n, used):
    n = re.sub(r'[\[\]:*?/\\]', '_', n or 'Sheet')[:31] or 'Sheet'
    base, k = n, 2
    while n.lower() in used:
        n = base[:28] + f'_{k}'; k += 1
    used.add(n.lower())
    return n


def _num(v):
    return bool(re.fullmatch(r'-?(0|[1-9]\d{0,14})(\.\d+)?', v)) if isinstance(v, str) else False


def write(path, sheets, rtl=True):
    """sheets: [(name, rows)] ; rows[0] is the header. Cells that look like plain numbers are stored as numbers only when `numbers=True` is
    passed as a 3rd tuple element (reports), never for ledger sheets (codes like 007 must stay text)."""
    used = set()
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        ct = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
        wb = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="{NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>']
        rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
        for k, sh in enumerate(sheets or [('Sheet1', [])], 1):
            name, rows = sh[0], sh[1]
            numbers = len(sh) > 2 and sh[2]
            ct.append(f'<Override PartName="/xl/worksheets/sheet{k}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
            wb.append(f'<sheet name="{escape(_sheet_name(name, used), {chr(34): "&quot;"})}" sheetId="{k}" r:id="rId{k}"/>')
            rels.append(f'<Relationship Id="rId{k}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{k}.xml"/>')
            width = max((len(r) for r in rows), default=0)
            w = [8] * width
            for r in rows:
                for c, v in enumerate(r):
                    w[c] = max(w[c], min(60, len(str(v if v is not None else '')) + 2))
            x = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{NS}"><sheetViews><sheetView workbookViewId="0"{" rightToLeft=\"1\"" if rtl else ""}>',
                 '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' if len(rows) > 1 else '', '</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>']
            if width:
                x.append('<cols>' + ''.join(f'<col min="{c + 1}" max="{c + 1}" width="{w[c]}" customWidth="1"/>' for c in range(width)) + '</cols>')
            x.append('<sheetData>')
            for ri, r in enumerate(rows, 1):
                x.append(f'<row r="{ri}">')
                for c, v in enumerate(r):
                    if v is None or v == '':
                        continue
                    ref = f'{_col(c)}{ri}'
                    if isinstance(v, bool):
                        v = 'TRUE' if v else 'FALSE'
                    s = ' s="1"' if ri == 1 else (' s="2"' if '\n' in str(v) else '')
                    if ri > 1 and numbers and (isinstance(v, (int, float)) or _num(v)):
                        x.append(f'<c r="{ref}"{s}><v>{v}</v></c>')
                    else:
                        x.append(f'<c r="{ref}" t="inlineStr"{s}><is><t xml:space="preserve">{escape(ILLEGAL.sub("", str(v))[:32000])}</t></is></c>')
                x.append('</row>')
            x.append('</sheetData></worksheet>')
            z.writestr(f'xl/worksheets/sheet{k}.xml', ''.join(x))
        ct.append('</Types>'); wb.append('</sheets></workbook>'); rels.append('<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
        z.writestr('[Content_Types].xml', ''.join(ct))
        z.writestr('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/workbook.xml', ''.join(wb)); z.writestr('xl/_rels/workbook.xml.rels', ''.join(rels))
        z.writestr('xl/styles.xml', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="{NS}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDE6F3"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')


def _unesc(s):
    return re.sub(r'&(#x?[0-9a-fA-F]+|amp|lt|gt|quot|apos);', lambda m: {'amp': '&', 'lt': '<', 'gt': '>', 'quot': '"', 'apos': "'"}.get(m.group(1)) or (chr(int(m.group(1)[2:], 16)) if m.group(1)[:2] in ('#x', '#X') else chr(int(m.group(1)[1:]))), s)


def _texts(xml):
    xml = re.sub(r'<rPh\b.*?</rPh>', '', xml, flags=re.S)
    return ''.join(_unesc(t) for t in re.findall(r'<t(?:\s[^>]*)?>(.*?)</t>', xml, flags=re.S))


def _ci(ref):
    c = 0
    for ch in re.match(r'[A-Za-z]+', ref).group(0).upper():
        c = c * 26 + ord(ch) - 64
    return c - 1, int(re.search(r'\d+', ref).group(0)) - 1


def read(path):
    """-> [(sheet name, rows)] with rows padded to the sheet width. Raises ValueError for anything that is not a readable workbook."""
    try:
        z = zipfile.ZipFile(path)
        if sum(i.file_size for i in z.infolist()) > 400 * 1024 * 1024:
            raise ValueError('فایل بیش از حد بزرگ است')
        wb = z.read('xl/workbook.xml').decode('utf-8')
        shared = []
        if 'xl/sharedStrings.xml' in z.namelist():
            shared = [_texts(m) for m in re.findall(r'<si(?:\s[^>]*)?>(.*?)</si>|<si\s*/>', z.read('xl/sharedStrings.xml').decode('utf-8'), flags=re.S)]
        rel = {m.group(1): m.group(2) for m in re.finditer(r'<Relationship\b[^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"', z.read('xl/_rels/workbook.xml.rels').decode('utf-8'))}
        rel.update({m.group(2): m.group(1) for m in re.finditer(r'<Relationship\b[^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"', z.read('xl/_rels/workbook.xml.rels').decode('utf-8'))})
        out = []
        for m in re.finditer(r'<sheet\b([^>]*)/?>', wb):
            at = m.group(1)
            name = _unesc(re.search(r'name="([^"]*)"', at).group(1)); rid = re.search(r'r:id="([^"]+)"', at) or re.search(r'\bid="([^"]+)"', at)
            tgt = rel.get(rid.group(1)) if rid else None
            if not tgt:
                continue
            tgt = tgt.lstrip('/') if tgt.startswith('/') else 'xl/' + tgt
            x = z.read(tgt).decode('utf-8'); cells = {}
            for c in re.finditer(r'<c\b([^>]*?)(/>|>(.*?)</c>)', x, flags=re.S):
                at2 = c.group(1); ref = re.search(r'\br="([A-Za-z]+\d+)"', at2)
                if not ref:
                    continue
                t = re.search(r'\bt="([^"]+)"', at2); t = t.group(1) if t else 'n'; body = c.group(3) or ''
                if t == 'inlineStr':
                    v = _texts(body)
                else:
                    vm = re.search(r'<v>(.*?)</v>', body, flags=re.S); v = _unesc(vm.group(1)) if vm else ''
                    if t == 's':
                        v = shared[int(v)] if v.isdigit() and int(v) < len(shared) else ''
                    elif t == 'b':
                        v = 'TRUE' if v == '1' else 'FALSE'
                    elif t == 'n' and re.fullmatch(r'-?\d+\.0+', v):
                        v = v.split('.')[0]
                ci, ri = _ci(ref.group(1))
                if ri < 1048576 and ci < 16384:
                    cells[(ri, ci)] = v
            h = max((r for r, _ in cells), default=-1) + 1; w = max((c for _, c in cells), default=-1) + 1
            out.append((name, [[cells.get((r, c), '') for c in range(w)] for r in range(h)]))
        if not out:
            raise ValueError('هیچ برگه‌ی قابل خواندنی در فایل نیست')
        return out
    except (zipfile.BadZipFile, KeyError, AttributeError, UnicodeDecodeError) as e:
        raise ValueError('این فایل یک فایل Excel (xlsx) سالم نیست') from e
