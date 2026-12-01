# Presentation Skill

A Claude skill that plans, researches, designs and builds **editable PowerPoint decks** (native text, shapes, charts, tables) with **real slide transitions and object animations**, in English or Arabic (RTL). It also redesigns/edits existing decks, exports PDF, tracks revisions and prepares decks for Canva import.

It is a working toolchain, not a prompt: a spec-to-PPTX generator, two OOXML motion engines, a validator, a renderer, a deck inspector and a project/research tracker, with a 15-test regression suite.

## Install

**Claude.ai / Claude Desktop (Skills):** download `presentation-skill.zip` (or zip this folder so `presentation-skill/SKILL.md` is at the top level), then *Settings -> Capabilities -> Skills -> Upload skill* (location of the menu may differ by plan/version). Requires code execution enabled.
**Claude Code:** `cp -r presentation-skill ~/.claude/skills/` (or `.claude/skills/` in a project).
**Standalone:** the scripts run without Claude.

Dependencies:
```bash
npm install                       # pptxgenjs, react, react-dom, react-icons, sharp  (Node 18+)
pip install -r requirements.txt   # python-pptx, lxml, Pillow                        (Python 3.9+)
# rendering/PDF: LibreOffice (soffice) and Poppler (pdftoppm)
python3 scripts/render_presentation.py --check
```
In Claude's code-execution sandbox most of these are preinstalled; the sandbox has no network, so `npm install` may be unavailable there.

## Quick start
```bash
python3 scripts/build_deck.py examples/five_slide_en.json out/five.pptx --render   # build, validate, render PNGs
python3 scripts/build_deck.py examples/arabic_rtl.json   out/arabic.pptx --pdf
python3 tests/run_tests.py                                                          # regression suite (15 tests)
```
Write your own `spec.json` (format: `references/WORKFLOW.md`; samples: `examples/`), then `build_deck.py`.

Other common commands:
```bash
python3 scripts/apply_transitions.py in.pptx out.pptx --type push --direction l --duration 0.6 --slides 2-5
python3 scripts/apply_animations.py  in.pptx out.pptx --auto --trigger onClick
python3 scripts/inspect_presentation.py deck.pptx                      # shape names, text, motion
python3 scripts/process_presentation.py extract old.pptx --out spec.json   # redesign an existing deck
python3 scripts/validate_presentation.py new.pptx --preserve-from old.pptx
python3 scripts/project_state.py --dir proj init --topic "..." --audience "..." --language ar --slides 8
node scripts/find_icons.js "growth money" --packs lu --sheet icons.png    # look at the sheet, then pick icons from real libraries
python3 scripts/fonts.py pick --mood modern --lang ar                       # Google Fonts pair + install links
python3 scripts/project_state.py --dir proj gate                            # design gate before building
```

## Layout of this folder
```
presentation-skill/
├── SKILL.md                      entry point (frontmatter + workflow)
├── README.md  LICENSE  package.json  requirements.txt
├── references/   WORKFLOW RESEARCH DESIGN ANIMATION ICONS POWERPOINT CANVA QUALITY-CHECK (.md)
├── scripts/      build_deck.py create_presentation.js apply_transitions.py apply_animations.py
│                 process_presentation.py inspect_presentation.py validate_presentation.py
│                 render_presentation.py project_state.py pptx_zip.py
│                 find_icons.js icon_lib.js fonts.py
├── assets/       themes/ (7 presets)  fonts/font_catalog.json (Google Fonts subset)  icons/ (user-supplied SVGs only)
│                 templates/sample_image.jpg (generated test image)
├── examples/     five_slide_en / ten_slide_en / arabic_rtl / data_heavy (.json), example_workflow.md
└── tests/        run_tests.py  TEST-REPORT.md  test_report.json
```

## What it can and cannot do (honest summary)
See `tests/TEST-REPORT.md` for the verified status of every feature. Highlights: animations/transitions are real OOXML, schema-valid, and independently parsed by LibreOffice, but **have not been played back in PowerPoint**; Canva integration is documented against the real tool schemas but **no Canva call has been executed**; research is a procedure plus a claim ledger (Claude does the browsing; the scripts cannot); Morph and PowerPoint-2010+ transitions fall back to fade in other viewers.

## Licence
MIT for this skill's code. Third-party packages keep their licences (see `LICENSE`); icon and font licences are per library/family (`find_icons.js --packs-list`, `fonts.py check`).
