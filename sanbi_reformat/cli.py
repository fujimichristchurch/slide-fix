# -*- coding: utf-8 -*-
import argparse, json, sys, time
from pathlib import Path
from . import __version__, fonts
from .extract import extract_songs, get_warnings
from .build import build_deck, auto_max_em
from .checklist import write_checklist

def main(argv=None):
    ap = argparse.ArgumentParser(prog='sanbi-reformat', description='Rebuild a worship-song deck: title slide + lyric slides (Word object with ruby) per section, using a template deck.')
    ap.add_argument('input', help='source .pptx (one PowerPoint section per song)')
    ap.add_argument('--template', help='template .pptx (default: the bundled MASTER_TEMPLATE.pptx)')
    ap.add_argument('--out', help='output .pptx (default: <input>_NEW.pptx)')
    ap.add_argument('--checklist', help='output checklist .docx (default: <input>_checklist.docx)')
    ap.add_argument('--font', help='OPTIONAL: path to your own msgothic.ttc. Default: a bundled free font (Noto Sans CJK) for the temporary previews.')
    ap.add_argument('--allow-fallback', action='store_true', help=argparse.SUPPRESS)   # kept for old scripts; no longer needed
    ap.add_argument('--overrides', help='JSON file with deck-specific fix-ups (see examples/sanbi_overrides.json)')
    ap.add_argument('--keep-first', type=int, default=0, help='number of leading sections to leave untouched (e.g. service-order slides)')
    ap.add_argument('--max-em', type=float, default=None, help='longest line, in 20pt character widths (default: worked out from the slide size)')
    ap.add_argument('--preview-ppp', type=int, default=12, help='preview picture pixels per Word point (default 12)')
    ap.add_argument('--supersample', type=int, default=2, help='draw previews this many times larger, then smooth down (default 2)')
    ap.add_argument('--limit', type=int, help='only convert the first N songs (for a quick test)')
    ap.add_argument('--version', action='version', version=__version__)
    a = ap.parse_args(argv)
    inp = Path(a.input)
    out = a.out or str(inp.with_name(inp.stem + '_NEW.pptx'))
    ck = a.checklist or str(inp.with_name(inp.stem + '_checklist.docx'))
    a.template = a.template or str(fonts.BUNDLED_TEMPLATE)
    font = fonts.resolve(a.font)
    if font['kind'] == 'free': print('Previews are drawn in the bundled free font. Open and save a slide in PowerPoint to replace its preview with Word\'s own (MS PGothic).')
    else: print('Previews are drawn with MS PGothic from', font['path'])
    ov = json.loads(Path(a.overrides).read_text(encoding='utf8')) if a.overrides else {}
    from . import lib
    max_em = a.max_em or auto_max_em(str(inp), a.template)
    lib.MAX_EM = max_em
    print('Longest line allowed: %.1f characters' % max_em)
    songs, repair, kept = extract_songs(str(inp), ov, a.keep_first, a.limit, max_em)
    print('%d songs found' % len(songs))
    t0 = time.time()
    def prog(i, n, name): print('  [%d/%d] %s' % (i, n, name), flush=True)
    res = build_deck(str(inp), out, a.template, songs, repair, kept, font, a.preview_ppp, a.supersample, ov.get('song_notes', []), prog)
    write_checklist(res, ck, Path(out).name, warnings=get_warnings())
    print('Wrote', out, '(%d slides)' % res['total']); print('Wrote', ck)
    if res['fallback_chars']: print('Characters missing from the font (drawn with a fallback):', res['fallback_chars'])
    w = get_warnings()
    if w:
        print('\n%d WARNING(S) - the result may not be what you expect:' % len(w), file=sys.stderr)
        for x in w: print('  ! ' + x, file=sys.stderr)
    print('Done in %.0fs' % (time.time() - t0))
    if any('NO LYRICS' in x or 'NOTHING WAS CONVERTED' in x for x in w): sys.exit(2)

if __name__ == '__main__': main()
