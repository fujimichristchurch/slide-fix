# -*- coding: utf-8 -*-
import re, zipfile, json
from .lib import *
from pptx import Presentation
from pptx.util import Emu


slides = []; SLIDE_W = 0; SLIDE_H = 0; MANUAL = {}; MANUAL_NOTE = {}; RUBY_Y_MAX = {}; RUBY_LINE1 = set()

def read_sections(path):
    """[(name, [slide numbers])] using the deck's own PowerPoint sections."""
    z = zipfile.ZipFile(path)
    pxml = z.read('ppt/presentation.xml').decode('utf8')
    ids = re.findall(r'<p:sldId id="(\d+)" r:id="(rId\d+)"', pxml)
    order = {i: n + 1 for n, (i, r) in enumerate(ids)}
    secs = []
    for name, sid, body in re.findall(r'<p14:section name="([^"]*)" id="([^"]*)"><p14:sldIdLst>(.*?)</p14:sldIdLst></p14:section>', pxml, re.S):
        nm = re.sub(r'&#x[dD];|&#xA;', ' ', name).replace('&amp;', '&').replace('&quot;', '"').strip()
        nm = re.sub(r'\s+', ' ', nm)
        secs.append([nm, [order[i] for i in re.findall(r'<p14:sldId id="(\d+)"', body)]])
    return secs

# ---------------------------------------------------------------- slide shape helpers
def stype(sh): return str(sh.shape_type).split('.')[-1].split(' ')[0]
def is_ole(sh): return 'OLE' in stype(sh)
PAGE_RE = re.compile(r'^\s*\d+\s*/\s*\d+\s*$')
BRK_RE = re.compile(u'^\\s*\u300c.+\u300d\\s*$')
KANA_ONLY = re.compile(u'^[\u3041-\u3096\u30a1-\u30faー ]+$')
def shape_text(sh):
    return sh.text_frame.text if sh.has_text_frame else ''
def clean_title(t):
    t = t.replace('\x0b', '\n').replace('\r', '\n')
    return [x.strip() for x in t.split('\n') if x.strip()]
def is_title_name(sh):
    return re.match(u'^(Title|タイトル|TextBox)', sh.name) is not None

def classify(slide):
    d = {'ole': [], 'title': [], 'bracket': [], 'page': [], 'ruby': [], 'lyric': [], 'empty': [], 'footer': []}
    cands = []
    for sh in slide.shapes:
        if is_ole(sh): d['ole'].append(sh); continue
        if not sh.has_text_frame: continue
        t = shape_text(sh).strip()
        if not t: d['empty'].append(sh); continue
        if sh.left is not None and sh.left >= SLIDE_W: continue      # off-slide copies
        if PAGE_RE.match(t): d['page'].append(sh); continue
        if BRK_RE.match(t): d['bracket'].append(sh); continue
        if KANA_ONLY.match(t) and sh.height < 450000 and sh.width < 1400000 and not sh.is_placeholder: d['ruby'].append(sh); continue
        cands.append((sh, t))
    foot_y = 0.80 * SLIDE_H if SLIDE_H else None
    for sh, t in cands:
        foot = foot_y is not None and sh.top is not None and sh.top > foot_y
        if foot and re.match(r'^\s*\d{1,3}\s*$', t): d['page'].append(sh); continue       # plain page number in the footer zone
        named_title = re.match(u'^(Title|タイトル)', sh.name) is not None
        textbox = sh.name.startswith('TextBox')
        if named_title or (len(cands) == 1 and textbox): d['title'].append(sh)
        elif textbox and foot: d['title'].append(sh); d['footer'].append(sh)        # song name written at the bottom
        elif textbox and not d['ole']: d['lyric'].append(sh)                          # slides of plain text boxes: these are the lyrics
        elif textbox: d['title'].append(sh)
        else: d['lyric'].append(sh)
    return d

# ---------------------------------------------------------------- per-slide lyric extraction
KANJI_RUN = re.compile(u'[\u4e00-\u9fff\u3005]+')

def _rows(boxes):
    bs = sorted(boxes, key=lambda b: (b.top, b.left))
    rows = []
    for b in bs:
        if rows and abs(b.top - rows[-1][0]) <= 170000: rows[-1][1].append(b)
        else: rows.append([b.top, [b]])
    return [sorted(r[1], key=lambda b: b.left) for r in rows]

def _apply_readings(l, readings):
    k = 0; nl = []
    for it in l:
        if it[0] != 't': nl.append(it); continue
        s = it[1]; pos = 0
        for m in KANJI_RUN.finditer(s):
            if m.start() > pos: nl.append(('t', s[pos:m.start()]))
            nl.append(('r', m.group(0), readings[k])); k += 1; pos = m.end()
        if pos < len(s): nl.append(('t', s[pos:]))
    return merge_text(nl)

def _groups(l): return sum(len(KANJI_RUN.findall(it[1])) for it in l if it[0] == 't')

def apply_ruby_boxes(lines, boxes):
    """row-by-row: k-th row of ruby boxes <-> k-th text line that contains kanji."""
    if not boxes: return lines, None, []
    rows = _rows(boxes)
    kl = [i for i, l in enumerate(lines) if l is not None and _groups(l) > 0]
    if len(rows) != len(kl):
        # global fallback
        rd = [shape_text(b).strip().replace(' ', '') for r in rows for b in r]
        tot = sum(_groups(lines[i]) for i in kl)
        if tot == len(rd):
            k = 0; out = list(lines)
            for i in kl:
                g = _groups(lines[i]); out[i] = _apply_readings(lines[i], rd[k:k + g]); k += g
            return out, 'converted:%d' % len(rd), []
        return lines, 'mismatch:%d rows / %d kanji lines (%d boxes / %d kanji groups)' % (len(rows), len(kl), len(rd), tot), []
    out = list(lines); bad = []; done = 0
    for r, i in zip(rows, kl):
        rd = [shape_text(b).strip().replace(' ', '') for b in r]
        if len(rd) == _groups(lines[i]):
            out[i] = _apply_readings(lines[i], rd); done += len(rd)
        else:
            bad.append(line_text(lines[i]))
    return out, 'converted:%d' % done, bad

def apply_positional(shape_lines, boxes):
    """one text shape per line: assign each kanji char to the nearest ruby box (by x) in the row above it"""
    out = []; used = set(); bad = []; done = 0
    for sh, items in shape_lines:
        s = ''.join(it[1] for it in items if it[0] == 't')
        if not s or not KANJI_RUN.search(s): out.append(items); continue
        n = len(s); cw = (sh.width - 182880) / float(n)
        cand = sorted([b for b in boxes if 120000 <= sh.top - b.top <= 420000], key=lambda b: b.left)
        starts = []
        for b in cand:
            st = int(round((b.left - sh.left + 20574) / cw))
            starts.append((st, b))
        new = []; i = 0
        smap = {st: b for st, b in starts}
        sl = sorted(smap)
        while i < n:
            if i in smap and KANJI_RE.match(s[i]):
                b = smap[i]; nxt = min([x for x in sl if x > i] + [n]); j = i
                while j + 1 < nxt and KANJI_RE.match(s[j + 1]): j += 1
                new.append(('r', s[i:j + 1], shape_text(b).strip().replace(' ', ''))); used.add(id(b)); done += 1; i = j + 1
            else:
                if new and new[-1][0] == 't': new[-1] = ('t', new[-1][1] + s[i])
                else: new.append(('t', s[i]))
                i += 1
        out.append(merge_text(new))
    unused = [b for b in boxes if id(b) not in used]
    return out, done, unused


# ---------------------------------------------------------------- warnings
WARNINGS = []
def warn(msg): WARNINGS.append(msg)
def get_warnings(): return list(WARNINGS)

# ---------------------------------------------------------------- lines made of separate text boxes
def _shape_sz(sh):
    try: x = sh._element.xml
    except Exception: return None
    v = [int(t) for t in re.findall(r'<a:rPr[^>]*\bsz="(\d+)"', x)]
    return max(v) if v else None

def try_fragments(slide, n=0):
    """Slides where each lyric line is cut into several small text boxes and furigana sits in separate small
    boxes above them. Returns (raw_lines, notes) or None if the slide is not built that way."""
    shapes = []
    for sh in slide.shapes:
        if is_ole(sh) or not sh.has_text_frame: continue
        t = shape_text(sh).strip()
        if not t or (sh.left is not None and sh.left >= SLIDE_W): continue
        if PAGE_RE.match(t) or BRK_RE.match(t): continue
        shapes.append(sh)
    if len(shapes) < 4: return None
    szs = [_shape_sz(s) for s in shapes]
    if all(szs):
        mx = max(szs); small = lambda s, z: z <= 0.72 * mx
    else:
        mh = max(s.height for s in shapes); small = lambda s, z: s.height <= 0.72 * mh
    ruby = [s for s, z in zip(shapes, szs) if small(s, z) and KANA_ONLY.match(shape_text(s).strip())]
    lyr = [s for s in shapes if s not in ruby]
    if not lyr: return None
    th = sorted(s.height for s in lyr)[len(lyr) // 2]
    lyr.sort(key=lambda s: s.top + s.height / 2.0)
    lines = []
    for s in lyr:
        c = s.top + s.height / 2.0
        if lines and abs(c - lines[-1][0]) <= 0.6 * th: lines[-1][1].append(s)
        else: lines.append([c, [s]])
    lines = [sorted(l[1], key=lambda s: s.left) for l in lines]
    if sum(1 for l in lines if len(l) >= 2) < 2: return None       # ordinary slide: one box per line
    # attach each furigana box to the lyric box below it
    owner = {}; unplaced = []
    for rb in ruby:
        rcx = rb.left + rb.width / 2.0; best = None
        for fr in lyr:
            dy = fr.top - rb.top
            if dy < -0.2 * th or dy > 1.8 * th: continue
            dx = 0 if fr.left <= rcx <= fr.left + fr.width else min(abs(rcx - fr.left), abs(rcx - fr.left - fr.width))
            if dx > 0.5 * th: continue
            sc = dx + 0.3 * abs(dy)
            if best is None or sc < best[0]: best = (sc, fr)
        if best: owner.setdefault(id(best[1]), []).append(rb)
        else: unplaced.append(rb)
    raw = []; centers = []; bad = []; done = 0
    for l in lines:
        items = []
        for fr in l:
            text = shape_text(fr).replace('\x0b', '').replace('\n', '')
            rbs = sorted(owner.get(id(fr), []), key=lambda b: b.left)
            runs = list(KANJI_RUN.finditer(text))
            if not rbs: items.append(('t', text)); continue
            if not runs:
                bad.append(shape_text(fr).strip() + '/' + u'、'.join(shape_text(b) for b in rbs)); items.append(('t', text)); continue
            if len(rbs) == len(runs): pairs = list(zip(runs, rbs))
            elif len(rbs) == 1:
                rcx = rbs[0].left + rbs[0].width / 2.0
                ci = (rcx - fr.left - 91440) / max(fr.width - 182880, 1) * len(text)
                m = min(runs, key=lambda m: 0 if m.start() <= ci <= m.end() else min(abs(ci - m.start()), abs(ci - m.end())))
                pairs = [(m, rbs[0])]
            else:
                bad.append(text.strip() + '/' + u'、'.join(shape_text(b) for b in rbs)); items.append(('t', text)); continue
            pos = 0
            for m, rb in sorted(pairs, key=lambda p: p[0].start()):
                if m.start() > pos: items.append(('t', text[pos:m.start()]))
                items.append(('r', m.group(0), shape_text(rb).strip().replace(' ', ''))); done += 1; pos = m.end()
            if pos < len(text): items.append(('t', text[pos:]))
        items, _ = paren_to_ruby(merge_text(items))
        raw.append(items); centers.append(sum(s.top + s.height / 2.0 for s in l) / len(l))
    # blank line between stanzas when the vertical gap is much larger than usual
    out = []
    gaps = [b - a for a, b in zip(centers, centers[1:])]
    med = sorted(gaps)[len(gaps) // 2] if gaps else 0
    for i, it in enumerate(raw):
        if i and med and gaps[i - 1] > 1.7 * med: out.append(None)
        out.append(it)
    notes = [('info', u'Lyrics were rebuilt from separate text boxes: %d lines, %d furigana boxes placed on kanji.' % (len(raw), done))]
    if unplaced: notes.append(('furi_box', u'%d furigana box(es) could not be placed above any text and were ignored: %s' % (len(unplaced), u'、'.join(shape_text(b).strip() for b in unplaced))))
    for b in bad: notes.append(('furi_box', u'A furigana box could not be matched to kanji (%s). Check this line.' % b))
    return out, notes

def is_fragment_slide(slide):
    try: return try_fragments(slide) is not None
    except Exception: return False


def try_wide_lines(shapes, boxes):
    """One text box per lyric line (any alignment) and small furigana boxes above. Character positions are
    estimated from the font size (every character one em wide). Returns (raw_lines, notes) or None."""
    if not shapes or not boxes: return None
    info = []
    for sh in shapes:
        txt = shape_text(sh).replace('\x0b', '')
        if '\n' in txt.strip('\n') or not txt.strip(): return None
        sz = _shape_sz(sh)
        if not sz: return None
        x = sh._element.xml
        algn = (re.findall(r'<a:pPr[^>]*algn="(\w+)"', x) or ['l'])[0]
        li = int((re.findall(r'lIns="(\d+)"', x) or [91440])[0]); ri = int((re.findall(r'rIns="(\d+)"', x) or [91440])[0])
        txt = txt.strip('\n'); em = sz * 127.0; n = len(txt)
        if algn == 'ctr': start = sh.left + sh.width / 2.0 - n * em / 2.0
        elif algn == 'r': start = sh.left + sh.width - ri - n * em
        else: start = sh.left + li
        info.append({'sh': sh, 'txt': txt, 'em': em, 'start': start, 'rubies': []})
    unplaced = []
    for rb in boxes:
        best = None
        for it in info:
            dy = it['sh'].top - rb.top
            if dy < -0.2 * it['sh'].height or dy > 2.2 * it['sh'].height: continue
            if best is None or dy < best[0]: best = (dy, it)
        if not best: unplaced.append(rb); continue
        it = best[1]
        idx = int((rb.left + rb.width / 2.0 - it['start']) // it['em'])
        txt = it['txt']; k = None
        for j in (idx, idx - 1, idx + 1):
            if 0 <= j < len(txt) and KANJI_RE.match(txt[j]): k = j; break
        if k is None: unplaced.append(rb); continue
        it['rubies'].append((rb.left + rb.width / 2.0, k, shape_text(rb).strip().replace(' ', '')))
    raw = []; done = 0
    for it in sorted(info, key=lambda i: (i['sh'].top, i['sh'].left)):
        txt = it['txt']; rs = it['rubies']
        owner = {}
        for m in KANJI_RUN.finditer(txt):
            inside = [r for r in rs if m.start() <= r[1] < m.end()]
            if not inside: continue
            inside.sort(key=lambda r: r[0])
            for j in range(m.start(), m.end()):
                cx = it['start'] + (j + 0.5) * it['em']
                owner[j] = min(range(len(inside)), key=lambda q: abs(inside[q][0] - cx)), inside
        items = []; j = 0
        while j < len(txt):
            if j in owner:
                q, inside = owner[j]; e = j
                while e + 1 < len(txt) and (e + 1) in owner and owner[e + 1][0] == q and owner[e + 1][1] is inside: e += 1
                items.append(('r', txt[j:e + 1], inside[q][2])); done += 1; j = e + 1
            else:
                items.append(('t', txt[j])); j += 1
        items, _ = paren_to_ruby(merge_text(items))
        raw.append(items)
    notes = [('info', u'Lyrics lines and furigana boxes were matched by position (%d furigana placed on %d lines).' % (done, len(raw)))]
    if unplaced: notes.append(('furi_box', u'%d furigana box(es) could not be placed on a kanji and were ignored: %s' % (len(unplaced), u'、'.join(shape_text(b).strip() for b in unplaced))))
    return raw, notes

def extract_block(n, song_title):
    """returns dict(src, lines(list of raw lines|None), notes[], ruby_status)"""
    slide = slides[n - 1]
    c = classify(slide)
    notes = []
    raw = []
    if n in MANUAL:
        raw = [l for l in MANUAL[n]]
        notes.append(('info', MANUAL_NOTE[n]))
        return {'src': n, 'raw': raw, 'notes': notes, 'cls': c}
    fr = None if c['ole'] else try_fragments(slide, n)
    if c['ole']:
        for sh in sorted(c['ole'], key=lambda s: s.top):
            raw += ole_to_rawlines(sh.ole_format.blob)
    elif fr:
        raw, fnotes = fr; notes += fnotes
    else:
        shapes = c['lyric']
        if n in (9, 10, 11, 12):
            shapes = [s for s in shapes if len(shape_text(s).strip()) > 3 or not re.match(r'^\d+\.?$', shape_text(s).strip())]
            shapes = [s for s in shapes if not re.match(r'^\s*\d+\.?\s*$', shape_text(s))]
        shapes = sorted(shapes, key=lambda s: (s.top, s.left))
        ymax = RUBY_Y_MAX.get(n)
        boxes = c['ruby']
        if ymax is not None: boxes = [b for b in boxes if b.top < ymax]
        wide = None if n in (9, 10, 11, 12) else try_wide_lines(shapes, boxes)
        if n in (9, 10, 11, 12):
            sl = []
            for sh in shapes:
                for l in txbody_to_rawlines(sh._element):
                    if l is not None: sl.append((sh, l))
            sl = [(sh, paren_to_ruby(l)[0]) for sh, l in sl]
            res, done, unused = apply_positional(sl, boxes)
            raw = res
            notes.append(('info', u'Furigana text boxes were converted to ruby (%d places).' % done))
            if unused: notes.append(('furi_box', u'%d furigana box(es) could not be placed on a kanji (%s). Please check this slide.' % (len(unused), u'、'.join(shape_text(b) for b in unused))))
        elif wide is not None:
            raw, wnotes = wide; notes += wnotes
        else:
            for sh in shapes:
                raw += txbody_to_rawlines(sh._element)
            while raw and raw[0] is None: raw.pop(0)
            first = line_text(raw[0]).strip() if raw and raw[0] else ''
            if first and (first.lower() == song_title.lower() or first.replace(' ', '') == song_title.replace(' ', '')):
                raw.pop(0); notes.append(('info', u'First line of the slide text repeated the song title and was removed (it is on the title slide).'))
                while raw and raw[0] is None: raw.pop(0)
            newraw = []; pn = 0
            for l in raw:
                if l is None: newraw.append(None); continue
                l2, k = paren_to_ruby(l); pn += k; newraw.append(l2)
            raw = newraw
            if pn: notes.append(('info', u'Furigana written in brackets (like 恵（めぐ）み) was converted to ruby (%d places).' % pn))
            if n in RUBY_LINE1:
                i0 = [i for i, l in enumerate(raw) if l is not None and _groups(l) > 0][0]
                raw[i0] = _apply_readings(raw[i0], [shape_text(b).strip() for b in sorted(boxes, key=lambda b: b.left)])
                boxes = []
            raw, st, bad = apply_ruby_boxes(raw, boxes)
            if st and st.startswith('mismatch'):
                notes.append(('furi_box', u'Furigana is in separate text boxes but they could not be matched to the kanji automatically (%s). Left without ruby - please add furigana.' % st[9:]))
            elif st:
                notes.append(('info', u'Furigana text boxes were converted to ruby (%s places).' % st.split(':')[1]))
            for t in bad:
                notes.append(('furi_box', u'Furigana boxes did not match the kanji on this line, so it was left without ruby: %s' % t))
    return {'src': n, 'raw': raw, 'notes': notes, 'cls': c}

def process_block(b, max_em=None):
    """raw lines -> display lines (dicts). returns lines list (dict|None) + notes"""
    out = []
    notes = list(b['notes'])
    wrapped_paras = 0; aligned = 0; failed = 0; verse = 0
    for l in b['raw']:
        if l is None:
            if out and out[-1] is not None: out.append(None)
            continue
        l = normalize_line(l)
        if not l: continue
        l, v = strip_verse_prefix(l); verse += v
        l = normalize_line(l)
        l, st = fix_whole_line_ruby(l)
        if st == 'aligned': aligned += 1
        if st == 'failed': failed += 1
        if not l: continue
        ds = wrap_line(l, max_em)
        if len(ds) > 1: wrapped_paras += 1
        for k, d in enumerate(ds):
            miss = [m.group(0) for it in d if it[0] == 't' for m in KANJI_RUN.finditer(it[1])]
            out.append({'items': d, 'wrapped': len(ds) > 1, 'miss': miss, 'src': b['src']})
    while out and out[-1] is None: out.pop()
    red = [it for l in out if l for it in l['items'] if it[0] == 'r' and not KANJI_RE.search(it[1])]
    if red: notes.append(('redundant', u'Ruby over kana (not kanji) - probably unnecessary: %s' % u'、'.join(u'%s《%s》' % (r[1], r[2]) for r in red)))
    if wrapped_paras: notes.append(('para', u'Lines in the source were long run-on paragraphs (%d). They were auto-split at spaces/phrases - check the line breaks.' % wrapped_paras))
    if aligned: notes.append(('align', u'Furigana was written as one long reading over the whole line (%d lines). It was auto-split per kanji - verify the readings.' % aligned))
    if failed: notes.append(('align_fail', u'Whole-line furigana could not be matched to the kanji (%d lines); those lines have no ruby.' % failed))
    return out, notes, verse

# ---------------------------------------------------------------- build songs
def _extract_songs_steps(path, overrides=None, keep_first=0, limit=None, max_em=None):
    """Generator yielding extraction progress dicts; returns (songs, repair_notes, kept_sections)."""
    global slides, SLIDE_W, SLIDE_H, MANUAL, MANUAL_NOTE, RUBY_Y_MAX, RUBY_LINE1
    del WARNINGS[:]
    ov = overrides or {}
    prs = Presentation(path)
    slides = list(prs.slides); SLIDE_W = prs.slide_width; SLIDE_H = prs.slide_height
    MANUAL = {int(k): [[tuple(it) for it in line] for line in v] for k, v in ov.get('manual_lines', {}).items()}
    MANUAL_NOTE = {int(k): v for k, v in ov.get('manual_notes', {}).items()}
    RUBY_Y_MAX = {int(k): v for k, v in ov.get('ruby_y_max', {}).items()}
    RUBY_LINE1 = set(int(x) for x in ov.get('ruby_first_line_only', []))
    no_title = set(int(x) for x in ov.get('no_title_slide', []))
    secs = read_sections(path)
    if not secs:
        # small deck without sections: the whole deck is one song (slide 1 = title, the rest = lyrics)
        c1 = classify(slides[0])
        cands = [t for t in (c1['title'] + c1['lyric']) if shape_text(t).strip()]
        nm = ' '.join(clean_title(shape_text(cands[0]))) if cands else 'Song'
        secs = [[nm, list(range(1, len(slides) + 1))]]
    repair = {}
    for sp in ov.get('section_splits', []):
        idx = [k for k, x in enumerate(secs) if x[0] == sp['section'] or x[0].startswith(sp['section'])]
        if not idx: continue
        i = idx[0]
        take = sp['take']
        secs[i][1] = [x for x in secs[i][1] if x not in take]
        secs.insert(i + 1, [sp['name'], list(take)])
        repair[sp['name'] + str(list(take))] = sp.get('note', '')
    kept = secs[:keep_first] if keep_first else []
    todo = secs[keep_first:] if keep_first else secs
    if limit: todo = todo[:limit]
    songs = []
    for name, sl in todo:
        s = {'section': name, 'src': sl, 'blocks': [], 'notes': [], 'title_lines': None, 'bracket': None}
        first = slides[sl[0] - 1]
        c0 = classify(first)
        tit_only = (not c0['ole']) and len(c0['title'] + c0['lyric']) == 1 and not c0['ruby'] and len(shape_text((c0['title'] + c0['lyric'])[0]).strip()) <= 40
        title_slide = sl[0] if tit_only and sl[0] not in no_title else None
        if sl[0] in no_title: title_slide = None
        lyric_slides = [x for x in sl if x != title_slide]
        tl = None
        if title_slide:
            t = (c0['title'] + c0['lyric'])[0]
            tl = clean_title(shape_text(t))
        else:
            for x in lyric_slides:
                if is_fragment_slide(slides[x - 1]): continue
                cx = classify(slides[x - 1])
                cand = [t for t in cx['title'] if shape_text(t).strip()]
                if cand: tl = clean_title(shape_text(cand[0])); break
        s['title_found'] = bool(tl)
        if not tl: tl = clean_title(name)
        s['title_lines'] = tl
        s['title_slide_src'] = title_slide
        br = None
        for x in lyric_slides:
            cx = classify(slides[x - 1])
            if cx['bracket']: br = shape_text(cx['bracket'][0]).strip().strip(u'\u300c\u300d'); break
        if not br:
            for x in lyric_slides:
                for f in classify(slides[x - 1])['footer']:
                    ft = shape_text(f).strip()
                    if re.sub(u'[\\s\u3000]', '', ft) == re.sub(u'[\\s\u3000]', '', ' '.join(tl)): br = ft; break
                if br: break
        s['bracket'] = br
        s['lyric_src'] = lyric_slides
        songs.append(s)
    total_src = sum(len(s['lyric_src']) for s in songs)
    yield {'phase': 'extract_scan', 'song_count': len(songs), 'total': total_src}
    done = 0
    for si, s in enumerate(songs):
        ttl = ' '.join(s['title_lines'])
        for xi, x in enumerate(s['lyric_src']):
            yield {
                'phase': 'extract',
                'song_index': si + 1,
                'song_count': len(songs),
                'song_title': ttl,
                'slide_num': x,
                'slide_in_song': xi + 1,
                'song_slides': len(s['lyric_src']),
                'current': done,
                'total': total_src,
            }
            b = extract_block(x, ttl)
            lines, notes, v = process_block(b, max_em)
            s['blocks'].append({'src': x, 'lines': lines, 'notes': notes})
            if not [l for l in lines if l]:
                warn(u'NO LYRICS FOUND on slide %d of "%s". The slide layout was not recognised, so nothing was converted for it.' % (x, ttl))
            for kind, msg in notes:
                if kind == 'furi_box': warn(u'Slide %d ("%s"): %s' % (x, ttl, msg))
            done += 1
        if not s['lyric_src']:
            warn(u'"%s" has a title slide but no lyric slides.' % ttl)
        elif not any(l for b in s['blocks'] for l in b['lines']):
            warn(u'NOTHING WAS CONVERTED for "%s": no lyric text was recognised on any of its %d lyric slide(s).' % (ttl, len(s['lyric_src'])))
    return songs, repair, kept

def extract_songs(path, overrides=None, keep_first=0, limit=None, max_em=None):
    """Return (songs, repair_notes, kept_sections). overrides: dict (see examples/sanbi_overrides.json)."""
    gen = _extract_songs_steps(path, overrides, keep_first, limit, max_em)
    while True:
        try:
            next(gen)
        except StopIteration as e:
            return e.value