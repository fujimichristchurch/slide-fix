# -*- coding: utf-8 -*-
import re, io, zipfile, unicodedata, math
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
def wq(t): return '{%s}%s' % (W, t)
def aq(t): return '{%s}%s' % (A, t)

MAX_EM = 14.5          # default max line width in 20pt "em" units (16:10 slide, template scale)
KANJI_RE = re.compile(u'[\u4e00-\u9fff\u3400-\u4dbf\u3005]')
KANA_RE = re.compile(u'[\u3041-\u3096\u30a1-\u30faー]')

# IR: a line is a list of items: ('t', text) | ('r', base, reading)

# ---------------------------------------------------------------- helpers
def kata2hira(s):
    out = []
    for c in s:
        o = ord(c)
        if 0x30a1 <= o <= 0x30f6: out.append(chr(o - 0x60))
        else: out.append(c)
    return ''.join(out)

def merge_text(items):
    out = []
    for it in items:
        if it[0] == 't':
            if not it[1]: continue
            if out and out[-1][0] == 't': out[-1] = ('t', out[-1][1] + it[1])
            else: out.append(it)
        else:
            out.append(it)
    return out

def line_text(items, with_ruby=False):
    s = ''
    for it in items:
        if it[0] == 't': s += it[1]
        else: s += (it[1] + u'《' + it[2] + u'》') if with_ruby else it[1]
    return s

def norm_ws_text(s):
    s = s.replace('\u200b', '').replace('\ufeff', '').replace('\t', ' ').replace('\xa0', ' ')
    def rep(m):
        run = m.group(0)
        return '\u3000' if ('\u3000' in run or len(run) >= 2) else ' '
    return re.sub(u'[ \u3000]+', rep, s)

def normalize_line(items):
    """collapse whitespace, trim ends, drop emoji notes"""
    items = [('t', norm_ws_text(re.sub(u'[\U0001F3B5\U0001F3B6\u266b]', '', it[1]))) if it[0] == 't' else it for it in items]
    items = merge_text(items)
    # trim leading
    while items and items[0][0] == 't':
        s = items[0][1].lstrip(' \u3000')
        if s: items[0] = ('t', s); break
        items.pop(0)
    while items and items[-1][0] == 't':
        s = items[-1][1].rstrip(' \u3000')
        if s: items[-1] = ('t', s); break
        items.pop()
    return items

VERSE_RE = re.compile(u'^[ \u3000]*(?:[0-9\uff10-\uff19]{1,2}|[\u2460-\u2469])(?:[ \u3000]*[.\uff0e:\uff1a,\uff0c\u3001)\uff09][ \u3000]*|[ \u3000]+)')
def strip_verse_prefix(items):
    if not items or items[0][0] != 't': return items, False
    s = items[0][1]
    m = VERSE_RE.match(s)
    if not m: return items, False
    rest = s[m.end():]
    if not rest and len(items) == 1: return items, False
    new = ([('t', rest)] if rest else []) + items[1:]
    return new, True

# ---------------------------------------------------------------- Word paragraph -> items
def parse_eq(instr):
    m = re.search(r'\\o\\ad\(\\s\\up\s*\d+\((.*?)\),(.*?)\)\s*$', instr.strip(), re.S)
    if m: return m.group(2), m.group(1)   # base, reading
    m = re.search(r'\\o\\ad\(\\s\\up\s*\d+\((.*?)\),(.*)\)', instr, re.S)
    if m: return m.group(2), m.group(1)
    return None

def para_to_lines(p):
    """Return list of raw lines (list of items) for one w:p; <w:br/> splits lines."""
    lines = [[]]
    state = {'in_field': False, 'sep': False, 'instr': ''}
    def emit(it): lines[-1].append(it)
    for r in p.iter(wq('r')):
        # skip runs that sit inside ruby (handled when we meet the w:ruby run)
        if any(a.tag in (wq('rt'), wq('rubyBase')) for a in r.iterancestors()): continue
        for ch in r:
            t = ch.tag
            if t == wq('fldChar'):
                ft = ch.get(wq('fldCharType'))
                if ft == 'begin': state.update(in_field=True, sep=False, instr='')
                elif ft == 'separate': state['sep'] = True
                elif ft == 'end':
                    if state['instr'].strip().startswith('EQ'):
                        res = parse_eq(state['instr'])
                        if res: emit(('r', res[0], res[1]))
                    state.update(in_field=False, sep=False, instr='')
            elif t == wq('instrText'):
                if state['in_field']: state['instr'] += ch.text or ''
            elif t == wq('t'):
                if state['in_field']: continue
                emit(('t', ch.text or ''))
            elif t == wq('ruby'):
                base = ''.join(x.text or '' for x in ch.find(wq('rubyBase')).iter(wq('t')))
                rt = ''.join(x.text or '' for x in ch.find(wq('rt')).iter(wq('t')))
                emit(('r', base, rt))
            elif t == wq('br'):
                if ch.get(wq('type')) in (None, 'textWrapping'): lines.append([])
            elif t == wq('tab'):
                emit(('t', ' '))
    return [merge_text(l) for l in lines]

def ole_to_rawlines(blob):
    """returns list of raw lines; blank paragraph -> None"""
    zz = zipfile.ZipFile(io.BytesIO(blob))
    root = etree.fromstring(zz.read('word/document.xml'))
    out = []
    for p in root.iter(wq('p')):
        ls = para_to_lines(p)
        for i, l in enumerate(ls):
            txt = line_text(l).strip(' \u3000')
            out.append(l if txt else None)
    return out

# ---------------------------------------------------------------- text shape -> raw lines
def txbody_to_rawlines(sp_el):
    out = []
    for p in sp_el.iter(aq('p')):
        cur = ''
        lines = []
        for ch in p:
            if ch.tag == aq('r') or ch.tag == aq('fld'):
                t = ch.find(aq('t'))
                cur += (t.text or '') if t is not None else ''
            elif ch.tag == aq('br'):
                lines.append(cur); cur = ''
        lines.append(cur)
        for l in lines:
            out.append([('t', l)] if l.strip(' \u3000') else None)
    return out

PAREN_RUBY = re.compile(u'([\u4e00-\u9fff\u3005]+)[ \u3000]*[\uff08(][ \u3000]*([\u3041-\u3096\u30a1-\u30faー ]+?)[ \u3000]*[\uff09)]')
def paren_to_ruby(items):
    out = []
    n = 0
    for it in items:
        if it[0] != 't': out.append(it); continue
        s = it[1]; pos = 0
        for m in PAREN_RUBY.finditer(s):
            if m.start() > pos: out.append(('t', s[pos:m.start()]))
            out.append(('r', m.group(1), m.group(2).replace(' ', ''))); n += 1
            pos = m.end()
        if pos < len(s): out.append(('t', s[pos:]))
    return merge_text(out), n

# ---------------------------------------------------------------- whole-line ruby alignment
def _align_one(text, reading):
    R = kata2hira(re.sub(u'[ \u3000]', '', reading))
    units = []
    i = 0
    while i < len(text):
        c = text[i]
        if KANJI_RE.match(c):
            j = i
            while j < len(text) and KANJI_RE.match(text[j]): j += 1
            units.append(('k', text[i:j])); i = j
        else:
            units.append(('c', c)); i += 1
    n = len(units)
    memo = {}
    def solve(ui, j):
        key = (ui, j)
        if key in memo: return memo[key]
        if ui == n:
            res = [] if j == len(R) else None
            memo[key] = res; return res
        kind, val = units[ui]
        res = None
        if kind == 'c':
            if val in u' \u3000' or not (KANA_RE.match(val) or val.isalnum()):
                r = solve(ui + 1, j)
                if r is not None: res = [('t', val)] + r
            elif j < len(R) and kata2hira(val) == R[j]:
                r = solve(ui + 1, j + 1)
                if r is not None: res = [('t', val)] + r
        else:
            for k in range(len(val), min(len(R) - j, len(val) * 5) + 1):
                r = solve(ui + 1, j + k)
                if r is not None:
                    res = [('r', val, R[j:j + k])] + r; break
        memo[key] = res
        return res
    r = solve(0, 0)
    return merge_text(r) if r is not None else None

def align_reading(text, reading):
    tp = [p for p in re.split(u'[ \u3000]+', text.strip(' \u3000')) if p]
    rp = [p for p in re.split(u'[ \u3000]+', reading.strip(' \u3000')) if p]
    if len(tp) == len(rp) and len(tp) > 1:
        out = []
        for a, b in zip(tp, rp):
            r = _align_one(a, b)
            if r is None: return None
            if out: out.append(('t', '\u3000'))
            out.extend(r)
        return merge_text(out)
    return _align_one(text.strip(' \u3000'), reading)

def fix_whole_line_ruby(items):
    """if an item is a ruby whose base is a whole phrase (kana+kanji mixed), realign. returns (items, status)"""
    out = []; status = None
    for it in items:
        if it[0] == 'r' and len(it[1]) >= 5 and re.search(u'[\u3041-\u30ff]', it[1]) and KANJI_RE.search(it[1]) and re.fullmatch(u'[\u3041-\u3096\u30a1-\u30faー \u3000]+', it[2]):
            al = align_reading(it[1], it[2])
            if al:
                out.extend(al); status = 'aligned'
            else:
                out.append(('t', it[1])); status = 'failed'
        else:
            out.append(it)
    return merge_text(out), status

# ---------------------------------------------------------------- widths / wrapping
def char_w(c):
    if c == '\u3000': return 1.0
    if c == ' ': return 0.3
    ea = unicodedata.east_asian_width(c)
    if ea in ('W', 'F'): return 1.0
    if c.isupper(): return 0.62
    if c.isdigit(): return 0.55
    if c in ".,;:'!|il": return 0.3
    if c in u'\u2019\u2018': return 0.3
    if ord(c) > 0x2000 and ea == 'A': return 1.0
    return 0.52

def item_w(it):
    if it[0] == 't': return sum(char_w(c) for c in it[1])
    return max(len(it[1]) * 1.0, len(it[2]) * 0.5)

def line_w(items): return sum(item_w(i) for i in items)

NO_START = set(u'\u3001\u3002\uff0c\uff0e\u300d\u300f\uff09\uff01\uff1f\u30fc\u3005\u3041\u3043\u3045\u3047\u3049\u3063\u3083\u3085\u3087\u30a1\u30a3\u30a5\u30a7\u30a9\u30c3\u30e3\u30e5\u30e7,.!?)\u3015\u2026')
NO_END = set(u'\u300c\u300e\uff08(\u3014')
PUNCT_BRK = set(u'\u3001\u3002\uff0c\uff0e,.!?\uff01\uff1f')

def to_units(items):
    units = []
    for it in items:
        if it[0] == 't':
            for c in it[1]: units.append(('t', c))
        else: units.append(it)
    return units

def u_w(u): return char_w(u[1]) if u[0] == 't' else max(len(u[1]) * 1.0, len(u[2]) * 0.5)
def u_is_space(u): return u[0] == 't' and u[1] in ' \u3000'

def from_units(us):
    return normalize_line(merge_text([u if u[0] == 'r' else ('t', u[1]) for u in us]))

def wrap_line(items, max_em=None):
    if max_em is None: max_em = MAX_EM
    items = normalize_line(items)
    if not items: return []
    if line_w(items) <= max_em: return [items]
    units = to_units(items)
    n = len(units)
    # break penalty between unit k-1 and k  (k in 1..n-1); None = forbidden
    def pen(k):
        a, b = units[k - 1], units[k]
        if u_is_space(a):
            return 0.0 if a[1] == '\u3000' else 4.0
        if u_is_space(b): return None   # break goes after the space; handled by a
        ca = a[1][-1] if a[0] == 'r' or a[0] == 't' else ''
        cb = b[0] == 't' and b[1] or ''
        if a[0] == 't' and b[0] == 't' and a[1].isascii() and b[1].isascii() and a[1].isalnum() and b[1].isalnum(): return None
        if b[0] == 't' and b[1] in NO_START: return None
        if a[0] == 't' and a[1] in NO_END: return None
        if a[0] == 't' and a[1] in PUNCT_BRK: return 3.0
        if a[0] == 't' and re.match(u'[\u3041-\u3096]', a[1]) and (b[0] == 'r' or (b[0] == 't' and re.match(u'[\u4e00-\u9fff\u30a1-\u30fa]', b[1]))): return 120.0
        if a[0] == 'r' and b[0] == 'r': return 60.0
        return 400.0
    P = [None] + [pen(k) for k in range(1, n)]
    pref = [0.0]
    for u in units: pref.append(pref[-1] + u_w(u))
    def width(a, b):    # units a..b-1 trimmed of spaces
        while a < b and u_is_space(units[a]): a += 1
        while b > a and u_is_space(units[b - 1]): b -= 1
        return pref[b] - pref[a]
    INF = 1e18
    dp = [INF] * (n + 1); prv = [-1] * (n + 1); dp[0] = 0.0
    for i in range(1, n + 1):
        for j in range(i - 1, -1, -1):
            if width(j, i) > max_em + 1e-9 and j < i - 1:
                # width is monotone in j (smaller j -> wider), stop
                if pref[i] - pref[j] > max_em + 6: break
                continue
            if j > 0 and P[j] is None: continue
            w = width(j, i)
            if w > max_em: continue
            if dp[j] >= INF: continue
            slack = max_em - w
            cost = dp[j] + 100 + (P[j] if j > 0 else 0) + (0.5 * slack * slack if i < n else 0.15 * slack * slack)
            if cost < dp[i]: dp[i] = cost; prv[i] = j
    if dp[n] >= INF:
        # fallback: hard cut by width
        res = []; cur = []; cw = 0
        for u in units:
            if cw + u_w(u) > max_em and cur: res.append(from_units(cur)); cur = []; cw = 0
            cur.append(u); cw += u_w(u)
        if cur: res.append(from_units(cur))
        return [r for r in res if r]
    cuts = []; i = n
    while i > 0: cuts.append((prv[i], i)); i = prv[i]
    cuts.reverse()
    return [from_units(units[a:b]) for a, b in cuts if from_units(units[a:b])]

# ---------------------------------------------------------------- chunking
def split_even(lines, maxn=4):
    n = len(lines)
    if n <= 5: return [lines]
    k = math.ceil(n / maxn)
    base, extra = divmod(n, k)
    out = []; pos = 0
    for i in range(k):
        sz = base + (1 if i < extra else 0)
        out.append(lines[pos:pos + sz]); pos += sz
    return out

def chunk_block(raw):
    """raw: list of line-dicts or None (blank). returns list of slides (list of line dicts)"""
    stanzas = []; cur = []
    for l in raw:
        if l is None:
            if cur: stanzas.append(cur); cur = []
        else: cur.append(l)
    if cur: stanzas.append(cur)
    groups = []
    for s in stanzas:
        if groups and len(groups[-1]) + len(s) <= 5 and (len(groups[-1]) < 3 or len(s) < 3):
            groups[-1] = groups[-1] + s
        else: groups.append(list(s))
    out = []
    for g in groups: out.extend(split_even(g))
    return out
