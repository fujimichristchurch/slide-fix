# -*- coding: utf-8 -*-
"""Write the post-processing checklist as a Word document with tick boxes."""
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.oxml.ns import qn

LABEL = {'para': 'Run-on lines', 'furi': 'No furigana', 'other': 'Furigana'}
COLOR = {'para': RGBColor(0x1F, 0x4E, 0x79), 'furi': RGBColor(0x9C, 0x57, 0x00), 'other': RGBColor(0x9C, 0x00, 0x06)}

def _run(p, text, bold=False, color=None, size=10.5):
    r = p.add_run(text); r.bold = bold; r.font.size = Pt(size)
    r.font.name = 'Arial'; r._element.rPr.rFonts.set(qn('w:eastAsia'), 'MS Gothic')
    if color is not None: r.font.color.rgb = color
    return r

def write_checklist(data, path, out_name='the new deck', kept=0):
    d = Document()
    for s in d.sections: s.left_margin = s.right_margin = Cm(1.9); s.top_margin = s.bottom_margin = Cm(1.9)
    d.add_heading('Items to check after conversion', 0)
    p = d.add_paragraph()
    _run(p, 'Slide numbers refer to %s. Each song is a section whose first slide is the title slide. Tick a box when you have fixed or confirmed the item.' % out_name)
    p = d.add_paragraph()
    _run(p, 'Run-on lines', True); _run(p, ' = the source was a paragraph and was split automatically.   ')
    _run(p, 'No furigana', True); _run(p, ' = kanji without ruby in the source.   ')
    _run(p, 'Furigana', True); _run(p, ' = furigana that could not be matched or converted.')
    clean = []
    for s in data['checklist']:
        if not s['title_flags'] and not s['slides']: clean.append(s['song']); continue
        h = d.add_heading(level=2); _run(h, s['song'], True, size=13); _run(h, '   (slides %d-%d)' % (s['first'], s['last']), color=RGBColor(0x66, 0x66, 0x66), size=10)
        for m in s['title_flags']:
            p = d.add_paragraph(); _run(p, u'\u2610  '); _run(p, 'Title / section: ', True); _run(p, m)
        for sl in s['slides']:
            p = d.add_paragraph(); _run(p, u'\u2610  '); _run(p, 'Slide %d (%s)  ' % (sl['slide'], sl['pos']), True)
            for i, f in enumerate(sl['flags']):
                if i: _run(p, '   |   ', color=RGBColor(0x99, 0x99, 0x99))
                _run(p, LABEL[f[0]] + ': ', True, COLOR[f[0]])
                _run(p, f[1] if f[0] == 'other' else ' / '.join(f[2]))
    d.add_heading('Songs with nothing flagged', level=2)
    d.add_paragraph(u'\u3001'.join(clean) or '(none)')
    d.save(path)
