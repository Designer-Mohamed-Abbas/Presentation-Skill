---
name: presentation-skill
description: Plan, research, design and build editable PowerPoint (.pptx) presentations with real slide transitions and object animations, in English or Arabic (RTL). Use this skill whenever the user wants a presentation, slide deck, pitch deck, lecture or talk slides, wants to redesign, restyle, translate or edit an existing .pptx, add or change transitions/animations, add charts/icons/timelines/stat slides, produce a PDF of slides, or prepare a deck for Canva import - even if they only say "make me slides" or "عرض تقديمي". Includes a source-verified research workflow, a design system, a spec-to-PPTX generator, animation/transition engines, validation and rendering tools, and project/revision tracking.
---

# Presentation Skill

Builds **editable** `.pptx` files (native text, shapes, charts, tables, transitions, animations) from a JSON deck spec, then validates and renders them. Never flattens slides to images.

All paths below are relative to this skill's folder. Run scripts from here, or give absolute paths.

## Operating mode (hybrid)

| Mode | When | Behaviour |
|---|---|---|
| **Autonomous** (default) | routine work | Choose layouts, type, colours, icons, motion; research and write content; build. Do not ask about things the user already answered. |
| **Approval checkpoints** | see below | Stop and ask once, clearly, with a recommendation. |
| **Direct** | user says "just do it / no questions" | Skip checkpoints; state assumptions in the final message. |

Ask for approval **before**: finalising an outline *if the user wants to approve plans*; substantially rewriting the user's own content; choosing between very different creative directions; replacing an existing deck's visual identity; touching an external connected service (Canva, Drive, email). Everything else is autonomous. Keep project state (below) so no answered question is asked twice.

## Workflow

1. **Intake** - topic, objective, audience, language (en/ar), slide count, duration, style, constraints, new vs existing PPTX. Ask only for what is missing and essential. Default 5 slides is a *minimum floor*, not a cap; never pad.
2. **Research** (if the deck makes factual claims) - read `references/RESEARCH.md`. Use web search/fetch; record each claim with `scripts/project_state.py note add`. Never invent facts, numbers, citations or URLs. No numbers in a deck that are not verified, or clearly labelled illustrative/estimate.
3. **Outline** - one message per slide; pick a layout per slide from the catalogue in `references/WORKFLOW.md`. Checkpoint here if the user asked to approve plans.
4. **Design sourcing (mandatory, do not skip)** - read `references/DESIGN.md` and `references/ICONS.md`.
   a. *Look at design references* for the deck's subject: web/image search the inspiration sites (Behance, Dribbble, Slidesgo, SlideModel, Canva, Pinterest, ...). Record >= 2 with `project_state.py ref add --kind design --site ... --query ... --takeaway "<the principle you took>"`.
   b. *Fonts from Google Fonts* (https://fonts.google.com/): `python3 scripts/fonts.py pick --mood <corporate|modern|friendly|elegant|bold|technical|editorial|playful|geometric|safe> --lang ar|en|both`, put the result in the spec as `"fonts"`, record `set design.fonts ...`. Google Fonts must be installed by whoever opens the deck (not embedded): ask once if that is acceptable, else use mood `safe`.
   c. *Icons from real libraries only*: `node scripts/find_icons.js "<keywords>" --packs lu --sheet icons.png`, **open the sheet and look**, choose, verify with `--verify`, keep ONE family (`set design.icon_family Lu`), record with `ref add --kind icon ...`. **Never write, draw or "generate" SVG/icon code yourself.**
   d. *Gate:* `python3 scripts/project_state.py --dir PROJECT gate` must pass before building (in direct mode, still do a-c; the gate is how the choices are recorded).
   e. Pick a bundled colour theme (`process_presentation.py list-themes`) or define colours; do not default to the same theme every time.
5. **Spec** - write `spec.json` (format in `references/WORKFLOW.md`; working samples in `examples/`).
6. **Build** - `python3 scripts/build_deck.py spec.json out.pptx --render` runs lint, generate, finish, transitions, animations, validate, render. Read `references/ANIMATION.md` before customising motion.
7. **QA** - read `references/QUALITY-CHECK.md`. **Look at every rendered PNG**, fix defects, rebuild. Do not claim success on a validator pass alone.
8. **Deliver** - the `.pptx` (+ PDF if asked), plus a short summary: slide count, design direction, sources, motion used, **known limitations**. Only say a file exists after it was built *and* validated.
9. **Revise** - edit the spec and rebuild (unchanged slides stay byte-identical in XML); use `process_presentation.py replace-text/delete/move` for in-place edits. Snapshot approved versions with `project_state.py snapshot`.

## Scripts (what each does)

| Script | Purpose |
|---|---|
| `scripts/build_deck.py` | One-command pipeline from spec to validated deck (+PDF/PNGs) |
| `scripts/create_presentation.js` | Spec to native PPTX (PptxGenJS): 15 layouts, charts, tables, icons, RTL, named objects |
| `scripts/apply_transitions.py` | Native `<p:transition>` incl. PowerPoint 2010+ types and Morph (fade fallback) |
| `scripts/apply_animations.py` | Native `<p:timing>`: entrance, emphasis, exit, motion paths; click/with/after sequencing |
| `scripts/process_presentation.py` | finish, set-theme, extract existing deck to spec, replace-text, delete, move |
| `scripts/inspect_presentation.py` | Read-only report of any deck; `--diff` shows which slides changed |
| `scripts/validate_presentation.py` | Package, geometry, fonts, contrast, motion, RTL, content checks (+ XSD if available) |
| `scripts/render_presentation.py` | PPTX to PDF to PNGs + contact sheet via LibreOffice |
| `scripts/project_state.py` | Requirements, outline, design references + **design gate**, revisions, outstanding requests, research ledger |
| `scripts/find_icons.js` | Search/verify/preview icons from real libraries (Lucide, Phosphor, Font Awesome, Material, ...) as a labelled sheet |
| `scripts/fonts.py` | Google Fonts catalog: `pick` a pair by mood, `check` a family, `report` which fonts a deck needs installed |
| `scripts/icon_lib.js` | Shared icon renderer: trims padding so every glyph is centred and equal in size |

Every script has `--help`. Dependencies: Node 18+ (`npm install`), Python 3.9+ (`pip install -r requirements.txt`), LibreOffice + Poppler for rendering. Check with `python3 scripts/render_presentation.py --check`.

## Hard rules

- **Honesty about capability.** Do not claim a transition/animation/Canva export/PDF unless it exists in the output and was verified. State what could not be tested (PowerPoint itself is never available here; animations are verified structurally and by LibreOffice parsing, not by playback).
- **Arabic = real RTL**: spec `meta.language: "ar"` mirrors layouts, sets paragraph `rtl`, right-aligns, and uses Arabic-capable fonts. Read `references/DESIGN.md` section "Arabic".
- **Motion has a purpose**: titles are carried by the slide transition; content is revealed in groups; one motion language per deck. Never animate everything.
- **Icons are never invented**: only names that exist in a real library (verified by lint) or an SVG file the user supplied. No hand-written SVG, no "generated" icons, no substitutions. One library family per deck. Respect licences (`find_icons.js --packs-list`); Font Awesome and BoxIcons need attribution. Do not claim an asset was downloaded when it was not.
- **Fonts**: choose from Google Fonts via `fonts.py` (or the safe pair). PPTX does not embed fonts: always give the user the `*_fonts.txt` install list the build produces, and say previews/PDF made without the fonts installed use substitutes.
- **Icon placement is checked, not assumed**: the validator fails if an icon is off-centre in its circle, wrong size, outside its card, or over text. Always look at the rendered slides.
- **Preserve user content** when redesigning: use `process_presentation.py extract` then `validate_presentation.py --preserve-from ORIGINAL.pptx`.
- Canva: read `references/CANVA.md`; never pretend a connection or a successful export.

## Reference files (load only when relevant)

`references/WORKFLOW.md` spec format, layouts, pipeline, revisions - **read first when building**
`references/RESEARCH.md` source hierarchy, verification, the 10 research sites
`references/DESIGN.md` layout, type, **Google Fonts selection**, colour, hierarchy, Arabic, inspiration sites
`references/ANIMATION.md` transitions and animations: catalogue, rules, XML facts, limits
`references/ICONS.md` icon workflow (find, look, verify), libraries, licensing, geometry
`references/POWERPOINT.md` library capabilities and gotchas, editing existing decks
`references/CANVA.md` Canva module
`references/QUALITY-CHECK.md` QA checklist and honest-reporting template
