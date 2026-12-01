# QUALITY CHECK

Run before every delivery. A passing validator is necessary, never sufficient.

## Commands
```
python3 scripts/validate_presentation.py out.pptx --spec spec.json        # add --preserve-from ORIGINAL.pptx for redesigns; --strict to fail on warnings
python3 scripts/render_presentation.py out.pptx --outdir renders --sheet    # then LOOK at every renders/slide-N.png
python3 scripts/inspect_presentation.py out.pptx                            # names, text, motion per slide
python3 scripts/apply_animations.py out.pptx --list ; python3 scripts/apply_transitions.py out.pptx --list
```
`python3 tests/run_tests.py` re-runs the skill's own regression suite (12 functional tests).

## Checklist
**Content** - every planned section present; no fabricated or unlabelled-illustrative numbers; every figure traceable in `research_notes.json` (`note check` clean); URLs well-formed and resolve to the cited source; no leftover placeholder/lorem/TODO; user text unchanged when asked to preserve (`--preserve-from`).
**Design** - nothing outside the slide or overlapping; no text below 10 pt (aim >= 12, body 14+); consistent title position/alignment; contrast OK; balanced density; layouts varied; one icon family; no clipped or overflowing text in the render (check boxes with the longest text first); numbers not split from units.
**Icons** - all names verified in a real library (lint); one family; icons centred in circles and inside cards (validator `icons` checks); no icon over text; look at every slide that has icons at full size, not just the contact sheet.
**Fonts** - `<deck>_fonts.txt` given to the user; chosen fonts present in the catalog or flagged; if previews were made without the fonts installed, say so (spacing may differ in PowerPoint); text boxes keep ~10% slack.
**Technical** - validator: 0 errors; opens in python-pptx; transitions listed as intended; animation targets exist; shape ids unique; charts are native; Arabic paragraphs carry `rtl`; PDF readable if requested (page count == slide count).
**Motion** - purposeful and consistent; sequence matches the story; no animation on everything.

## What the tools cannot tell you
Visual taste; whether PowerPoint will offer a repair; animation *playback* and timing feel; real font rendering (LibreOffice substitutes fonts - Calibri/Cambria are metric-compatible, others approximate; Arabic fonts may fall back to DejaVu Sans); Morph behaviour; how Canva/Google Slides/Keynote treat motion. Say which of these you could not test.

## Delivery message template
- File(s): `out.pptx` (and `out.pdf` if requested) - exist and validated (state result: N errors, M warnings).
- What it is: slide count, language, format, design direction (theme + motif), layouts used.
- Sources: references slide / research notes location; anything unverified is labelled.
- Motion: transitions (types, durations), animations (what, trigger mode).
- Limitations: untested in PowerPoint playback; font substitution; anything dropped or approximated (e.g. Morph falls back to fade; Canva may drop motion).
- Next: offer specific revisions.
Never say "created" or "tested" for anything not actually built or run.
