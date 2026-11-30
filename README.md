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
    --template MASTER_TEMPLATE.pptx \
    --font /path/to/msgothic.ttc \
    --keep-first 1 \
    --overrides examples/sanbi_overrides.json
```

Outputs `INPUT_NEW.pptx` and `INPUT_checklist.docx` next to the input. Try `--limit 3` first to convert only three songs.

| Option | Meaning |
|---|---|
| `--template` | Template deck: slide 1 = title slide, then a lyric slide with an embedded Word object, a 「song」 text box and an `n/N` text box |
| `--font` | Your own `msgothic.ttc` (see below). Remembered in `~/.sanbi_reformat.json` after first use, or set `MSGOTHIC_PATH` |
| `--allow-fallback` | Draw **draft** previews with a free CJK font if MS PGothic is missing |
| `--keep-first N` | Leave the first N sections untouched (e.g. a service-order section) |
| `--overrides FILE` | Deck-specific JSON fix-ups (see `examples/`) |
| `--max-em` | Longest line, in 20pt character widths (default 14.5) |
| `--preview-ppp` | Preview resolution, pixels per Word point (default 12) |
| `--limit N` | Convert only the first N songs |

## Browser version (no terminal, nothing uploaded)

`docs/index.html` is a web page that runs the converter inside your browser (Pyodide). You pick your deck, the template and your `msgothic.ttc`; the files are processed on your computer and are not uploaded or stored anywhere. It is meant for small decks (slide 1 = title, the rest = lyrics; a deck with no sections is treated as one song).

To publish it: in GitHub go to **Settings -> Pages -> Deploy from a branch -> main / docs**. The repository can be **public** because it contains no font and no decks. (Pages on a *private* repository needs a paid GitHub plan.) If you change any file in `sanbi_reformat/`, copy it to `docs/py/sanbi_reformat/` as well.

Status: the Python code behind the page was tested here on a 5-slide deck, but the page itself (Pyodide in a real browser) has **not** been tested. The first load needs an internet connection and takes about a minute.

## Run it on GitHub (no terminal)

Use a **private** repository.

1. Create a private repository and upload this project (Add file -> Upload files).
2. Upload your deck, your template and (optionally) `msgothic.ttc` into the `inputs/` folder.
3. Open **Actions -> Reformat deck -> Run workflow**. Check the file names, set "Only convert the first N songs" to `3` for a first test, and run.
4. When the run finishes (about 7 minutes for a full 70-song deck), open it and download **converted-deck** at the bottom: the new .pptx and the checklist .docx.

Notes:

- Without `inputs/msgothic.ttc` the run stops, unless you tick **allow_draft_font**, which makes DRAFT previews in a free font.
- The font is Microsoft's. Keeping it in a private repository is your call under your own licence; do not make the repository public with it inside.
- GitHub's web upload accepts files up to 25 MB each. Larger decks need Git or GitHub Desktop.
- Result files are kept for 7 days.
- This workflow has not been run on GitHub yet; the first run may need small fixes.

## The font: who needs what?

MS PGothic is a Microsoft font and **cannot be included in this repository**.

- **The person who runs the tool** needs a copy of `msgothic.ttc` once. The tool uses it to *draw the preview pictures* shown on the slides. It is remembered after the first run. Nobody else needs the path.
- **People who open or present the finished deck** need nothing from this tool. The preview pictures are stored inside the .pptx, so the slides look the same on every computer.
- **Editing a lyric slide** (double-clicking the Word object) needs MS PGothic installed on *that* computer. It comes with Microsoft Office on Windows and Mac. If it is missing, Word substitutes another font and the refreshed preview will look different.

`msgothic.ttc` holds three fonts: MS Gothic, MS UI Gothic and **MS PGothic**. The tool checks the file really contains MS PGothic.

Where to find it:

- **Windows:** `C:\Windows\Fonts\msgothic.ttc`
- **Mac with Microsoft Office:** open *Font Book*, search "MS Gothic", right-click → *Show in Finder*. It may also be inside `Microsoft Word.app/Contents/Resources/DFonts/`.

## Template requirements

- Slide 1: a title slide (a centred title placeholder; any animation is copied).
- A later slide with an embedded Word object (the Word file is used as the skeleton, so its styles, ruby settings, and `docGrid` line pitch are kept), a `「…」` text box and an `n/N` text box.
- The template's slide size may differ from the input deck's; positions and text sizes are scaled.
- Slides are generated with a black background and white text.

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
