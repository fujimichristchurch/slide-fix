# -*- coding: utf-8 -*-
import argparse, json, sys, time
from pathlib import Path
from . import __version__, fonts
from .extract import extract_songs
from .build import build_deck
from .checklist import write_checklist

def main(argv=None):
    ap = argparse.ArgumentParser(prog='sanbi-reformat', description='Rebuild a worship-song deck: title slide + lyric slides (Word object with ruby) per section, using a template deck.')
    ap.add_argument('input', help='source .pptx (one PowerPoint section per song)')
    ap.add_argument('--template', required=True, help='template .pptx (a title slide, then a lyric slide with an embedded Word object, 「song」 footer and n/N)')
    ap.add_argument('--out', help='output .pptx (default: <input>_NEW.pptx)')
    ap.add_argument('--checklist', help='output checklist .docx (default: <input>_checklist.docx)')
    ap.add_argument('--font', help='path to your own msgothic.ttc (contains MS PGothic). Remembered after the first use.')
    ap.add_argument('--allow-fallback', action='store_true', help='draw DRAFT previews with a free CJK font when MS PGothic is not available')
    ap.add_argument('--overrides', help='JSON file with deck-specific fix-ups (see examples/sanbi_overrides.json)')
    ap.add_argument('--keep-first', type=int, default=0, help='number of leading sections to leave untouched (e.g. service-order slides)')
    ap.add_argument('--max-em', type=float, default=14.5, help='longest line, in 20pt character widths (default 14.5)')
    ap.add_argument('--preview-ppp', type=int, default=12, help='preview picture pixels per Word point (default 12)')
    ap.add_argument('--supersample', type=int, default=2, help='draw previews this many times larger, then smooth down (default 2)')
    ap.add_argument('--limit', type=int, help='only convert the first N songs (for a quick test)')
    ap.add_argument('--version', action='version', version=__version__)
    a = ap.parse_args(argv)
    inp = Path(a.input)
    out = a.out or str(inp.with_name(inp.stem + '_NEW.pptx'))
    ck = a.checklist or str(inp.with_name(inp.stem + '_checklist.docx'))
    font = fonts.resolve(a.font, a.allow_fallback)
    if font['kind'] == 'fallback': print('WARNING: MS PGothic not found - previews are drafts drawn with a substitute font.', file=sys.stderr)
    else: print('Using MS PGothic from', font['path'])
    ov = json.loads(Path(a.overrides).read_text(encoding='utf8')) if a.overrides else {}
    from . import lib
    lib.MAX_EM = a.max_em
    songs, repair, kept = extract_songs(str(inp), ov, a.keep_first, a.limit, a.max_em)
    print('%d songs found' % len(songs))
    t0 = time.time()
    def prog(i, n, name): print('  [%d/%d] %s' % (i, n, name), flush=True)
    res = build_deck(str(inp), out, a.template, songs, repair, kept, font, a.preview_ppp, a.supersample, ov.get('song_notes', []), prog)
    write_checklist(res, ck, Path(out).name)
    print('Wrote', out, '(%d slides)' % res['total']); print('Wrote', ck)
    if res['fallback_chars']: print('Characters missing from the font (drawn with a fallback):', res['fallback_chars'])
    print('Done in %.0fs' % (time.time() - t0))

if __name__ == '__main__': main()
