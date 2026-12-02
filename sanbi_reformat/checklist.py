# -*- coding: utf-8 -*-
"""Write the post-processing checklist as a Word document with tick boxes.
Two parts: 'Needs to be addressed' (something is missing or must be fixed/decided)
and 'Needs to be verified' (the tool made a guess or a change that should be checked)."""
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.oxml.ns import qn

LABEL = {'para': 'Run-on lines', 'furi': 'No furigana', 'other': 'Furigana'}
COLOR = {'para': RGBColor(0x1F, 0x4E, 0x79), 'furi': RGBColor(0x9C, 0x57, 0x00), 'other': RGBColor(0x9C, 0x00, 0x06)}
GREY = RGBColor(0x66, 0x66, 0x66)

ADDRESS_TITLE_KEYS = ('differs from the section name', 'title-only', 'does not look like part', 'near-duplicate')

def title_flag_kind(m):
    return 'address' if any(k in m for k in ADDRESS_TITLE_KEYS) else 'verify'

def slide_flag_kind(f):
    if f[0] == 'furi': return 'address'                      # kanji with no furigana
    if f[0] == 'para': return 'verify'                       # auto-split run-on lines
    return 'verify' if 'verify the readings' in f[1] else 'address'   # unmatched / unconverted furigana vs auto-aligned

def _run(p, text, bold=False, color=None, size=10.5):
    r = p.add_run(text); r.bold = bold; r.font.size = Pt(size)
    r.font.name = 'Arial'; r._element.rPr.rFonts.set(qn('w:eastAsia'), 'MS Gothic')
    if color is not None: r.font.color.rgb = color
    return r

def _split(data):
    """-> {'address': [(song, title_msgs, slide_items)], 'verify': [...]}"""
    out = {'address': [], 'verify': []}
    for s in data['checklist']:
        for kind in ('address', 'verify'):
            tm = [m for m in s['title_flags'] if not m.startswith('No title was found') and title_flag_kind(m) == kind]
            sl = []
            for x in s['slides']:
                fl = [f for f in x['flags'] if slide_flag_kind(f) == kind]
                if fl: sl.append((x['slide'], x['pos'], fl))
            if tm or sl: out[kind].append((s, tm, sl))
    return out

def summarize_checklist(data, warnings=None):
    """Return a JSON-serializable summary of checklist findings and warnings."""
    parts = _split(data)
    def fmt_part(items):
        res = []
        for s, tm, sl in items:
            res.append({
                'song': s['song'],
                'first': s['first'],
                'last': s['last'],
                'title_flags': list(tm),
                'slides': [
                    {
                        'slide': slide,
                        'pos': pos,
                        'flags': [
                            {
                                'kind': f[0],
                                'label': LABEL[f[0]],
                                'text': f[1] if f[0] == 'other' else ' / '.join(f[2]),
                            }
                            for f in fl
                        ],
                    }
                    for slide, pos, fl in sl
                ],
            })
        return res
    address = fmt_part(parts['address'])
    verify = fmt_part(parts['verify'])
    n_address = sum(len(s['title_flags']) + sum(len(sl['flags']) for sl in s['slides']) for s in address)
    n_verify = sum(len(s['title_flags']) + sum(len(sl['flags']) for sl in s['slides']) for s in verify)
    w = list(warnings or [])
    clean = [s['song'] for s in data['checklist'] if not [m for m in s['title_flags'] if not m.startswith('No title was found')] and not s['slides']]
    return {
        'warnings': w,
        'address': address,
        'verify': verify,
        'n_address': n_address,
        'n_verify': n_verify,
        'clean_songs': clean,
        'has_problems': bool(w or n_address or n_verify),
    }

def _song_block(d, s, tm, sl):
    h = d.add_heading(level=3); _run(h, s['song'], True, size=12.5); _run(h, '   (slides %d-%d)' % (s['first'], s['last']), color=GREY, size=10)
    for m in tm:
        p = d.add_paragraph(); _run(p, u'\u2610  '); _run(p, 'Title / section: ', True); _run(p, m)
    for slide, pos, fl in sl:
        p = d.add_paragraph(); _run(p, u'\u2610  '); _run(p, 'Slide %d (%s)  ' % (slide, pos), True)
        for i, f in enumerate(fl):
            if i: _run(p, '   |   ', color=RGBColor(0x99, 0x99, 0x99))
            _run(p, LABEL[f[0]] + ': ', True, COLOR[f[0]])
            _run(p, f[1] if f[0] == 'other' else ' / '.join(f[2]))

def write_checklist(data, path, out_name='the new deck', kept=0, warnings=None):
    d = Document()
    for sec in d.sections: sec.left_margin = sec.right_margin = Cm(1.9); sec.top_margin = sec.bottom_margin = Cm(1.9)
    d.add_heading('Items to check after conversion', 0)
    p = d.add_paragraph()
    _run(p, 'Slide numbers refer to %s. Each song is a section whose first slide is the title slide. Tick a box when the item is done.' % out_name)
    if warnings:
        d.add_heading('Warnings - the conversion may be incomplete', 1)
        for w in warnings:
            p = d.add_paragraph(); _run(p, u'\u2610  '); _run(p, w, color=RGBColor(0xA4, 0x26, 0x2C))
    parts = _split(data)
    n_a = sum(len(tm) + sum(len(f) for _, _, f in sl) for _, tm, sl in parts['address'])
    n_v = sum(len(tm) + sum(len(f) for _, _, f in sl) for _, tm, sl in parts['verify'])
    p = d.add_paragraph()
    _run(p, 'Part 1 - Needs to be addressed', True); _run(p, ': %d items in %d songs. Something is missing or must be fixed or decided.\n' % (n_a, len(parts['address'])))
    _run(p, 'Part 2 - Needs to be verified', True); _run(p, ': %d items in %d songs. The tool made a change or a guess that should be checked.' % (n_v, len(parts['verify'])))
    p = d.add_paragraph()
    _run(p, 'Run-on lines', True); _run(p, ' = the source was a paragraph; split automatically.   ')
    _run(p, 'No furigana', True); _run(p, ' = kanji with no ruby in the source.   ')
    _run(p, 'Furigana', True); _run(p, ' = furigana that was matched, aligned or could not be converted.')
    d.add_page_break()
    d.add_heading('Part 1 - Needs to be addressed', 1)
    p = d.add_paragraph(); _run(p, 'Kanji with no furigana, furigana the tool could not convert, duplicate or misplaced slides, and titles that conflict.', color=GREY)
    for s, tm, sl in parts['address']: _song_block(d, s, tm, sl)
    d.add_page_break()
    d.add_heading('Part 2 - Needs to be verified', 1)
    p = d.add_paragraph(); _run(p, 'Lines split automatically, furigana aligned automatically, titles with brackets or prefixes, and moved or rebuilt slides.', color=GREY)
    for s, tm, sl in parts['verify']: _song_block(d, s, tm, sl)
    clean = [s['song'] for s in data['checklist'] if not [m for m in s['title_flags'] if not m.startswith('No title was found')] and not s['slides']]
    d.add_heading('Songs with nothing flagged', 2)
    d.add_paragraph(u'\u3001'.join(clean) or '(none)')
    d.add_heading('What was changed automatically (no action needed)', 2)
    for t in ['Every song starts with a title slide, followed by lyric slides of 3-5 lines (fewer only where the source had fewer). The footer shows the song name in 「 」 and n/N, where N counts lyric slides.',
              'Verse numbers (1. 2: etc.) and the music-note mark were removed from the lyrics.',
              'Furigana written in brackets or in separate text boxes was converted to ruby where it could be matched.',
              'Ruby uses the template settings (MS PGothic 20 pt, ruby 10 pt). The lyric block sits slightly above the middle.',
              'Slides with 5 lines use a slightly smaller object so they clear the footer.',
              'Previews inside the Word objects are approximate pictures; double-click an object in PowerPoint to refresh it from Word.']:
        d.add_paragraph(t, style='List Bullet')
    d.save(path)