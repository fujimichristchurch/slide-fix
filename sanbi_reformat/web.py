# -*- coding: utf-8 -*-
"""Entry point used by the browser page (Pyodide). Also usable from Python."""
from . import fonts, lib
from .extract import extract_songs, get_warnings
from .build import build_deck, auto_max_em
from .checklist import write_checklist

def run(deck, template, font_path, out_pptx, out_docx, max_em=None, ppp=12, supersample=2, log=print):
    font = fonts.resolve(font_path) if font_path else {'path': '/work/bundled_font.ttc', 'index': 0, 'kind': 'free'}
    max_em = max_em or auto_max_em(deck, template)
    lib.MAX_EM = max_em
    songs, repair, kept = extract_songs(deck, {}, 0, None, max_em)
    log('%d song(s) found: %s' % (len(songs), ', '.join(' '.join(s['title_lines']) for s in songs)))
    def prog(i, n, name): log('Building %d/%d: %s' % (i, n, name))
    res = build_deck(deck, out_pptx, template, songs, repair, kept, font, ppp, supersample, [], prog)
    write_checklist(res, out_docx, 'the converted deck', warnings=get_warnings())
    flagged = sum(len(c['slides']) + len(c['title_flags']) for c in res['checklist'])
    log('Done: %d slides, %d items in the checklist.' % (res['total'], flagged))
    for x in get_warnings(): log('WARNING: ' + x)
    return res['total']
