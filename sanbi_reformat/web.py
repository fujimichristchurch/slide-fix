# -*- coding: utf-8 -*-
"""Entry point used by the browser page (Pyodide). Also usable from Python."""
import json
from . import fonts, lib
from .extract import extract_songs, _extract_songs_steps, get_warnings
from .build import build_deck, _build_deck_steps, auto_max_em
from .checklist import write_checklist, summarize_checklist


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


async def run_async(
    deck,
    template,
    font_path,
    out_pptx,
    out_docx,
    max_em=None,
    ppp=12,
    supersample=2,
    log=print,
    on_progress=None,
    yield_fn=None,
):
    async def step_ui():
        if yield_fn is not None:
            await yield_fn()

    def emit(ev):
        if on_progress is not None:
            on_progress(json.dumps(ev, ensure_ascii=False))

    emit({'phase': 'read_deck'})
    await step_ui()

    font = fonts.resolve(font_path) if font_path else {'path': '/work/bundled_font.ttc', 'index': 0, 'kind': 'free'}
    max_em = max_em or auto_max_em(deck, template)
    lib.MAX_EM = max_em

    songs = []
    repair = {}
    kept = []
    gen = _extract_songs_steps(deck, {}, 0, None, max_em)
    while True:
        try:
            ev = next(gen)
        except StopIteration as stop:
            songs, repair, kept = stop.value
            break
        emit(ev)
        if ev.get('phase') == 'extract_scan':
            log('%d song(s) found: %s' % (len(songs), ', '.join(' '.join(s['title_lines']) for s in songs)))
        await step_ui()

    if not songs:
        log('0 song(s) found.')

    def prog(i, n, name):
        log('Building %d/%d: %s' % (i, n, name))

    res = None
    bgen = _build_deck_steps(deck, out_pptx, template, songs, repair, kept, font, ppp, supersample, [], prog)
    while True:
        try:
            ev = next(bgen)
        except StopIteration as stop:
            res = stop.value
            break
        emit(ev)
        await step_ui()

    emit({'phase': 'checklist'})
    await step_ui()

    warnings = get_warnings()
    write_checklist(res, out_docx, 'the converted deck', warnings=warnings)
    summary = summarize_checklist(res, warnings=warnings)

    flagged = sum(len(c['slides']) + len(c['title_flags']) for c in res['checklist'])
    log('Done: %d slides, %d items in the checklist.' % (res['total'], flagged))
    for x in warnings:
        log('WARNING: ' + x)

    emit({'phase': 'done'})
    await step_ui()

    return json.dumps({
        'total_slides': res['total'],
        'flagged': flagged,
        'checklist': summary,
    }, ensure_ascii=False)
