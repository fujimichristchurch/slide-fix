# sanbi-reformat

Rebuild a worship-song PowerPoint deck from a template that uses **an embedded Word object with furigana (ruby)**.

For every song (one PowerPoint *section* per song) the tool:

- makes a **title slide** (first slide of the section),
- splits the lyrics into slides of **3–5 lines**,
- puts each slide's lyrics in an **embedded Word object** with real ruby, using your template's font, size and ruby settings,
- adds the **「song name」** footer and an **n/N** counter (N = number of lyric slides),
- converts furigana that was written as `恵（めぐ）み` or as separate text boxes into real ruby,
- writes a **Word checklist** with tick boxes for everything that needs a human look (run-on paragraphs, kanji without furigana, unclear titles, mismatched furigana boxes).

It was built for one specific deck (`SANBI_MASTER.pptx`), so a few deck-specific fix-ups live in `examples/sanbi_overrides.json`.

## Install

```bash
pip install -r requirements.txt        # Python 3.9+
```

## Use

```bash
python -m sanbi_reformat INPUT.pptx \
    --keep-first 1 \
    --overrides examples/sanbi_overrides.json
```

Outputs `INPUT_NEW.pptx` and `INPUT_checklist.docx` next to the input. Try `--limit 3` first to convert only three songs.

| Option | Meaning |
|---|---|
| `--template` | Template deck (default: the bundled `MASTER_TEMPLATE.pptx`): slide 1 = title slide, then a lyric slide with an embedded Word object, a 「song」 text box and an `n/N` text box |
| `--font` | Optional: your own `msgothic.ttc`. Default: the bundled free font. Remembered in `~/.sanbi_reformat.json` after first use, or set `MSGOTHIC_PATH` |
| `--keep-first N` | Leave the first N sections untouched (e.g. a service-order section) |
| `--overrides FILE` | Deck-specific JSON fix-ups (see `examples/`) |
| `--max-em` | Longest line, in 20pt character widths (default: worked out from the slide size) |
| `--preview-ppp` | Preview resolution, pixels per Word point (default 12) |
| `--limit N` | Convert only the first N songs |

## Browser version (no terminal, nothing uploaded)

`docs/index.html` is a web page that runs the converter inside your browser (Pyodide). You pick your deck (the template and a free font are built in; you can choose your own); the files are processed on your computer and are not uploaded or stored anywhere. It is meant for small decks (slide 1 = title, the rest = lyrics; a deck with no sections is treated as one song).

To publish it: in GitHub go to **Settings -> Pages -> Deploy from a branch -> main / docs**. The repository can be **public**: it contains only an openly licensed font, your template and the code (do not upload song decks or Microsoft fonts to a public repository). (Pages on a *private* repository needs a paid GitHub plan.) If you change any file in `sanbi_reformat/` (except `__init__.py`), copy it to `docs/py/sanbi_reformat/` as well.

Status: the Python code behind the page was tested here on a 5-slide deck, but the page itself (Pyodide in a real browser) has **not** been tested. The first load needs an internet connection and takes about a minute.

## Run it on GitHub (no terminal)

1. Create a repository and upload this project (Add file -> Upload files). It can be private or public; a private one is better if your song decks are not public.
2. Upload your deck into the `inputs/` folder.
3. Open **Actions -> Reformat deck -> Run workflow**. Check the file name, set "Only convert the first N songs" to `3` for a first test, and run.
4. When it finishes (about 7 minutes for a full 70-song deck), download **converted-deck** at the bottom of the run page: the new .pptx and the checklist .docx.

Notes: the template and the free font are already in the repository, so nothing else is needed. If you upload your own `inputs/msgothic.ttc`, the workflow uses it for the temporary previews (keep that repository private; the font is Microsoft's). GitHub's web upload accepts files up to 25 MB each; results are kept 7 days. This workflow has not been run on GitHub yet, so the first run may need small fixes.

## Fonts, the template, and the previews

Nothing here needs a Microsoft font, and the template is included.

- **Bundled:** `docs/assets/fonts/NotoSansCJK-Regular.ttc` (Noto Sans CJK, SIL Open Font License 1.1, unmodified, licence text next to it) and `docs/assets/templates/MASTER_TEMPLATE.pptx`. Both are used by default.
- **What the font is for:** only the temporary preview *pictures* shown on the lyric slides. The Word document inside each object names **MS PGothic** and nothing else.
- **Getting the real result:** in PowerPoint, open a lyric slide's object (double-click) and click away, then save. Word then draws a fresh preview in your own MS PGothic and it replaces the temporary picture. `tools/RefreshWordObjects.bas` is a PowerPoint macro that does this for every lyric slide in batches (see below).
- **Optional:** pass `--font /path/to/msgothic.ttc` (your own copy, never put it in a public repository) to draw the temporary previews in MS PGothic too. The tool checks that the file really contains MS PGothic.
- **People who open the finished deck** need nothing from this tool. Editing an object needs MS PGothic on that computer (included with Microsoft Office).

## Template requirements

- Slide 1: a title slide (a centred title placeholder; any animation is copied).
- A later slide with an embedded Word object (the Word file is used as the skeleton, so its styles, ruby settings, and `docGrid` line pitch are kept), a `「…」` text box and an `n/N` text box.
- The template's slide size may differ from the input deck's; positions and text sizes are scaled.
- Slides are generated with a black background and white text.

## Refreshing the previews with the macro

`tools/RefreshWordObjects.bas` was confirmed to work on the author's Mac. For each lyric slide it opens the Word object, selects all text, switches bold on and off (which makes Word redraw its own preview in MS PGothic) and saves the Word document. It saves the deck every 8 slides, pauses every 12 slides so you can close the open Word windows, and tags finished objects so you can stop and run it again.

1. In PowerPoint: Tools > Macro > Visual Basic Editor > File > Import File... > `RefreshWordObjects.bas`.
2. Run `RefreshAllWordObjects` (on a copy of the deck first). `ResetWordRefresh` clears the "done" tags.

## Which slide layouts it understands

- Word objects with ruby (`w:ruby`) or Word `EQ` furigana field codes.
- One text box per lyric line, with furigana in small boxes above.
- A big text box with several lines, with furigana boxes floating above (matched row by row).
- **Lines cut into several text boxes** (for example a kanji alone in its own box, the rest of the line in another, furigana in a small box above each kanji). The tool groups boxes into lines by height, sorts them left to right, and puts each small kana-only box on the box beneath it. Furigana boxes are told apart from lyric boxes by font size.
- Furigana written in brackets, like `恵（めぐ）み`.

If a slide's layout is not recognised, the tool **warns you**: it prints the warnings at the end (exit code 2 when nothing was converted), the web page shows them in red, and they are listed at the top of the checklist.

## What it cannot do

- **Previews are pictures I draw, not Word's own rendering.** They are high-resolution bitmaps (white text, transparent background). In PowerPoint, double-click an object and click away to let Word replace the picture with its own preview. Do not assume that looks identical; check a few slides.
- Source slides that are plain paragraphs are split at spaces and phrase gaps by a guess. They are flagged in the checklist.
- Furigana in separate text boxes is matched to kanji by position or by row order. When it does not fit, the line is left without ruby and flagged.
- Whole-line furigana (one long reading over a full line) is auto-aligned to kanji; typos in the reading make it fail and the line is flagged.
- Only tested on one deck and PowerPoint's file validator / LibreOffice rendering; **not** tested by opening in PowerPoint itself. Test on a copy.

## How it works (short)

`extract.py` reads each section's slides (Word objects, text boxes, furigana boxes), `lib.py` handles ruby parsing (`w:ruby` and `EQ` field codes), line wrapping and chunking, `build.py` writes the new slides, Word objects and previews, and `checklist.py` writes the .docx.

## Tests

```bash
python -m pytest tests     # or run the functions in tests/test_lib.py directly
```

## Licence

MIT for the code. MS PGothic is not included and remains Microsoft's.
