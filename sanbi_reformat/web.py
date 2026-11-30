# -*- coding: utf-8 -*-
"""Entry point used by the browser page (Pyodide). Also usable from Python."""
from . import fonts, lib
from .extract import extract_songs
from .build import build_deck
from .checklist import write_checklist

def run(deck, template, font_path, out_pptx, out_docx, max_em=14.5, ppp=12, supersample=2, log=print):
    font = fonts.resolve(font_path, allow_fallback=False)
    lib.MAX_EM = max_em
    songs, repair, kept = extract_songs(deck, {}, 0, None, max_em)
    log('%d song(s) found: %s' % (len(songs), ', '.join(' '.join(s['title_lines']) for s in songs)))
    def prog(i, n, name): log('Building %d/%d: %s' % (i, n, name))
    res = build_deck(deck, out_pptx, template, songs, repair, kept, font, ppp, supersample, [], prog)
    write_checklist(res, out_docx, 'the converted deck')
    flagged = sum(len(c['slides']) + len(c['title_flags']) for c in res['checklist'])
    log('Done: %d slides, %d items in the checklist.' % (res['total'], flagged))
    return res['total']
