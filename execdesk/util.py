"""Small, dependency-free helpers: names that are safe on Windows, case-insensitive path keys, Persian text, Jalali dates, time."""
import os, re, sys, datetime, unicodedata

META = '_ExecDesk'                                   # per-project folder (database, trash, stage, backups, macros)
CASEFOLD = sys.platform == 'win32'                   # Windows paths are case-insensitive; tests may switch this on
BAD = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
RESERVED = {'CON', 'PRN', 'AUX', 'NUL', *(f'COM{i}' for i in range(1, 10)), *(f'LPT{i}' for i in range(1, 10))}
CODE_RE = re.compile(r'^([A-Za-z\u0600-\u06FF]{1,4}-\d+) - (.+)$')      # "A-001 - title"
LOCAL_OFFSET_MIN = None                              # tests set this; None = the computer's own offset


def clean(s, limit=120):
    """A name that Windows accepts: no forbidden characters, no trailing dot/space, no reserved device names."""
    s = BAD.sub('_', s or '').strip().rstrip('. ')
    if s.split('.')[0].upper() in RESERVED:
        s = '_' + s
    return s[:limit].rstrip('. ') or '_'


def exp_name(it):
    """The name an item must have on disk: "CODE - title" + extension (title only when there is no code)."""
    base = f"{it['code']} - {it['title']}" if it['code'] else it['title']
    return clean(base) + (it['ext'] or '')


def nk(rel):
    """Comparison key of a relative path: '/' separators, case-folded on Windows."""
    if rel is None:
        return None
    rel = rel.replace('\\', '/')
    return rel.lower() if CASEFOLD else rel


def natural(s):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r'(\d+)', s or '~')]


def longpath(p):
    """\\\\?\\ prefix so Windows accepts paths longer than 259 characters."""
    p = str(p)
    if os.name == 'nt' and len(p) > 240 and not p.startswith('\\\\?\\'):
        p = os.path.abspath(p)
        return '\\\\?\\UNC\\' + p[2:] if p.startswith('\\\\') else '\\\\?\\' + p
    return p


# ---------------------------------------------------------------- Persian text
def fa(s):
    """Normalise for searching: Arabic yeh/kaf -> Persian, remove tatweel/diacritics/ZWNJ, Persian & Arabic digits -> ASCII, lower case."""
    if not s:
        return ''
    s = str(s).replace('\u064a', '\u06cc').replace('\u0643', '\u06a9').replace('\u0640', '').replace('\u200c', ' ')
    s = ''.join(c for c in unicodedata.normalize('NFKC', s) if not unicodedata.category(c).startswith('M'))
    return s.translate({ord(c): str(i) for i, c in enumerate('۰۱۲۳۴۵۶۷۸۹')}).translate({ord(c): str(i) for i, c in enumerate('٠١٢٣٤٥٦٧٨٩')}).lower()


def g2j(gy, gm, gd):
    gdm = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334]
    gy2 = gy + 1 if gm > 2 else gy
    days = 355666 + 365 * gy + (gy2 + 3) // 4 - (gy2 + 99) // 100 + (gy2 + 399) // 400 + gd + gdm[gm - 1]
    jy = -1595 + 33 * (days // 12053); days %= 12053
    jy += 4 * (days // 1461); days %= 1461
    if days > 365:
        jy += (days - 1) // 365; days = (days - 1) % 365
    jm, jd = (1 + days // 31, 1 + days % 31) if days < 186 else (7 + (days - 186) // 30, 1 + (days - 186) % 30)
    return jy, jm, jd


# ---------------------------------------------------------------- time (UTC in the database, local + Jalali for people)
def now_utc():
    return datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')


def parse_iso(s):
    try:
        return datetime.datetime.strptime(s, '%Y-%m-%dT%H:%M:%SZ')
    except (TypeError, ValueError):
        return None


def is_iso(s):
    return parse_iso(s) is not None


def add_days(iso, n):
    return (parse_iso(iso) + datetime.timedelta(days=n)).strftime('%Y-%m-%dT%H:%M:%SZ')


def add_months(iso, n):
    d = parse_iso(iso); t = d.year * 12 + d.month - 1 + n; y, m = divmod(t, 12); m += 1
    dim = [31, 29 if (y % 4 == 0 and y % 100 != 0) or y % 400 == 0 else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m - 1]
    return d.replace(year=y, month=m, day=min(d.day, dim)).strftime('%Y-%m-%dT%H:%M:%SZ')


def local_offset(iso=None):
    if LOCAL_OFFSET_MIN is not None:
        return LOCAL_OFFSET_MIN
    d = parse_iso(iso) if iso else datetime.datetime.utcnow()
    loc = d.replace(tzinfo=datetime.timezone.utc).astimezone()
    return int(loc.utcoffset().total_seconds() // 60)


def jalali(iso, with_time=True):
    """UTC ISO -> "1405/09/11 14:30" in the computer's local time; '' for empty/invalid input."""
    d = parse_iso(iso)
    if not d:
        return ''
    d = d + datetime.timedelta(minutes=local_offset(iso))
    jy, jm, jd = g2j(d.year, d.month, d.day)
    return f'{jy:04d}/{jm:02d}/{jd:02d}' + (f' {d.hour:02d}:{d.minute:02d}' if with_time else '')


def human(n):
    n = float(n or 0)
    for u in ('B', 'KB', 'MB', 'GB', 'TB'):
        if n < 1024 or u == 'TB':
            return f'{n:.0f} {u}' if u == 'B' else f'{n:.1f} {u}'
        n /= 1024
