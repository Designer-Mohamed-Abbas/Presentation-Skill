# WORKFLOW: spec format, layouts, pipeline, revisions

## Contents
1. Pipeline  2. Spec format  3. Layout catalogue  4. Naming convention  5. Existing decks  6. Revisions  7. Hybrid checkpoints

## 1. Pipeline
```
spec.json --create_presentation.js--> raw.pptx --process_presentation.py finish--> --apply_transitions.py--> --apply_animations.py--> out.pptx
                                                                                          validate_presentation.py  /  render_presentation.py
```
`python3 scripts/build_deck.py spec.json out.pptx [--pdf] [--render] [--no-motion] [--no-validate]` runs all of it. Run the stages separately when debugging. `node scripts/create_presentation.js spec.json --lint` checks a spec without building.

`finish` is not optional: it renames title placeholders (PptxGenJS drops their names), makes shape ids unique (PptxGenJS can duplicate the slide-number id, which would make animations ambiguous), removes dangling content-type entries and zip folder entries, and writes the theme colours/fonts into the theme part.

## 2. Spec format
```jsonc
{
  "meta":   {"title": "", "author": "", "language": "en|ar", "format": "16:9|4:3|wide", "footer": ""},
  "theme":  "teal-trust",            // preset name, or {"name":"", "colors":{...}, "fonts":{"en":{"head":"","body":""},"ar":{...}}}
  "motion": {"transition": {"type":"fade","duration":0.7},          // default; "none" allowed
             "first_slide_transition": {...}, "by_layout": {"section": {"type":"push","direction":"l"}},
             "trigger": "afterPrevious|onClick", "animations": "auto|none", "duration": 0.5},
  "slides": [ {"layout": "...", ...fields..., "notes": "speaker notes", "source": "footnote text",
               "transition": {...}|"none", "animations": [ {...} ]|"none"} ]
}
```
Image paths are relative to the spec file. Theme presets: teal-trust, midnight-executive, warm-terracotta, forest-moss, berry-cream, charcoal-minimal, coral-energy (`assets/themes/*.json`; copy one to make a custom theme: keys primary, secondary, accent, dark, light, soft, text, muted, chart[6]).
Arabic: set `meta.language` to `"ar"`; everything mirrors automatically.

**Before writing the spec, pass the design gate** (`project_state.py gate`): >= 2 design references looked at and recorded, fonts chosen (`fonts.py pick`), one icon family chosen and verified (`find_icons.js`). See SKILL.md step 4.

## 3. Layout catalogue (15)
| layout | required | optional | notes |
|---|---|---|---|
| `title` | title | label, subtitle, author, date | dark, decorative circles |
| `section` | title | number, subtitle | divider in primary colour |
| `icon_rows` | title, items[2-6] `{icon, heading, text}` | | 2-3 items: rows; 4-6: 2-column grid |
| `bullets` | title, bullets[] | icon, source | text left, big icon panel right; max 6 bullets |
| `text_image` | title, image | bullets or text, alt, caption, source | image is cover-cropped to fit |
| `comparison` | title, left, right `{heading, icon, points[]}` | verdict | |
| `timeline` | title, events[3-6] `{date, heading, text}` | | horizontal, alternating labels |
| `process` | title, steps[3-5] `{heading, text, icon}` | | numbered cards with arrows |
| `stats` | title, stats[2-4] `{value, label, source}` | note | big-number cards |
| `chart` | title, chart `{type, labels[], series[{name,values[]}], unit, format, showValues}` | bullets, source | native chart: bar, barh, line, area, pie, doughnut |
| `table` | title, columns[], rows[][] | colW[], source | max ~8 rows; native table |
| `image_full` | image | title, caption | full-bleed image with text panel |
| `quote` | quote | author | dark |
| `conclusion` | title, points[] | cta | dark, numbered takeaways |
| `references` | references[] `{text,url}` or strings | title | hyperlinks; 2 columns if > 6 |

Choose the layout by what the content *is* (sequence -> timeline/process, numbers -> stats/chart, two options -> comparison). Vary layouts; do not use the same one on consecutive slides. Icons: see `ICONS.md`. Icon names must exist in a real library: an unknown name is a lint **error** with "did you mean" suggestions (never an empty circle). Fonts: optional spec-level `"fonts": {"ar": {"head":"","body":""}, "en": {...}}` overrides the theme fonts (choose with `fonts.py pick`).

Limits are enforced by lint (e.g. stats needs 2-4 entries). Keep text short: titles under ~60 characters, card text under ~110 characters. The validator warns on likely overflow; the render proves it.

## 4. Naming convention (what motion keys on)
Shapes are named by the generator: `hero-N` (title-slide items), `reveal-N[:role]` (one reveal group per N; roles card/circle/icon/heading/text/stat/chart/line/...), `title`, `source`, `caption`, `decor-N` (decoration, exempt from bounds checks), `bg-image`. Explicit animations target these names (globs allowed: `reveal-2:*`). For an existing deck, run `inspect_presentation.py deck.pptx` to list real shape names.

## 5. Existing decks
- *Redesign, keep text:* `process_presentation.py extract in.pptx --out spec.json --media-dir media` -> edit theme/layouts in the spec -> `build_deck.py` -> `validate_presentation.py out.pptx --preserve-from in.pptx` (fails if any original paragraph is missing). Extraction maps text slides to `bullets`, tables to `table`, simple category charts to `chart`, picture+text to `text_image`; it warns about anything it cannot map. It does not carry over custom shapes, SmartArt, animations or master design: say so.
- *Small edit:* `process_presentation.py replace-text in out --find A --replace B --slide N` changes only that slide's XML (all other zip parts stay byte-identical). Text split across runs is collapsed into the first run of the paragraph (formatting of later runs is lost; mention it).
- *Structure:* `delete`, `move` (via python-pptx; parts are re-serialised).
- *Motion only:* `apply_transitions.py` / `apply_animations.py` work on any deck without rebuilding. `--clear` removes motion.

## 6. Revisions and continuity
`scripts/project_state.py init --topic ... --audience ... --language ... --slides N` creates `project.json` (requirements, outline, design, animation, outstanding requests) and `research_notes.json`. Keep the working spec at `<project>/spec.json`. After each approved version: `project_state.py snapshot --deck out.pptx --note "approved"`. Changes -> edit spec -> rebuild -> `inspect_presentation.py old.pptx --diff new.pptx` to confirm only intended slides changed. `restore N` brings an earlier spec back; revisions are never deleted. Record pending asks with `request add` and tick them with `request done`.

Revision requests -> action: change palette = change `theme`; one slide = edit that slide's entry; fonts = theme `fonts`; icons = `icon` fields; animation/transition = `motion` or per-slide fields; add/remove slide = edit `slides` (then rebuild; if the user approved the design, do not change `theme`).

## 7. Checkpoints
Outline approval (if requested), large content rewrites, choosing between very different looks, restyling an existing deck, any external service. Present the outline as a numbered list: slide title, layout, one-line message. Offer a recommendation. After approval, record `outline_approved true` in project state and continue without re-asking.
