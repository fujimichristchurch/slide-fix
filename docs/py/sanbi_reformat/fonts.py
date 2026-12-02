# -*- coding: utf-8 -*-
"""Locate and validate the user's own copy of MS PGothic (never bundled: Microsoft licence)."""
import json, os, sys
from pathlib import Path
from fontTools.ttLib import TTCollection, TTFont

CONFIG = Path.home() / '.sanbi_reformat.json'
ASSETS = Path(__file__).resolve().parent.parent / 'docs' / 'assets'
BUNDLED_FONT = ASSETS / 'fonts' / 'NotoSansCJK-Regular.ttc'      # SIL OFL 1.1, unmodified
BUNDLED_TEMPLATE = ASSETS / 'templates' / 'MASTER_TEMPLATE.pptx'
ENV = 'MSGOTHIC_PATH'
GUESSES = [
    r'C:\Windows\Fonts\msgothic.ttc',
    '/Library/Fonts/Microsoft/MS Gothic.ttf',
    '/Applications/Microsoft Word.app/Contents/Resources/DFonts/msgothic.ttc',
    '/System/Library/Fonts/Supplemental/MS Gothic.ttc',
]
FALLBACKS = [
    '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc',
    '/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc',
    '/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc',
    r'C:\Windows\Fonts\YuGothR.ttc',
]

def find_pgothic_index(path):
    """Return the face index of 'MS PGothic' inside a .ttc/.ttf, or None."""
    p = str(path)
    try:
        if p.lower().endswith('.ttc'):
            fonts = TTCollection(p).fonts
        else:
            fonts = [TTFont(p)]
    except Exception:
        return None
    for i, f in enumerate(fonts):
        try:
            if 'pgothic' in (f['name'].getDebugName(4) or '').lower().replace(' ', ''): return i
        except Exception:
            pass
    return None

def remembered():
    try: return json.loads(CONFIG.read_text()).get('msgothic')
    except Exception: return None

def remember(path):
    try: CONFIG.write_text(json.dumps({'msgothic': str(path)}))
    except Exception: pass

def resolve(cli_path=None, allow_fallback=True):
    """returns dict(path, index, kind). kind: 'pgothic' (your own MS PGothic) or 'free' (bundled Noto Sans CJK).
    The font is only used to draw the temporary preview pictures; Word replaces them with its own when an
    object is opened in PowerPoint."""
    for cand in [cli_path, os.environ.get(ENV), remembered()] + GUESSES:
        if cand and Path(cand).is_file():
            idx = find_pgothic_index(cand)
            if idx is not None:
                if cand == cli_path: remember(cand)
                return {'path': str(cand), 'index': idx, 'kind': 'pgothic'}
            if cand == cli_path:
                sys.exit('The file you gave (%s) does not contain MS PGothic. Use msgothic.ttc, or leave --font out to use the bundled free font.' % cand)
    if BUNDLED_FONT.is_file(): return {'path': str(BUNDLED_FONT), 'index': 0, 'kind': 'free'}
    for cand in FALLBACKS:
        if Path(cand).is_file(): return {'path': cand, 'index': 0, 'kind': 'free'}
    sys.exit('No font found. The bundled font docs/assets/fonts/NotoSansCJK-Regular.ttc is missing.')
