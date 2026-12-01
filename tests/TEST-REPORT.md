# Test report

Environment: Linux sandbox, Node 22, Python 3.12, PptxGenJS 4.0.1, python-pptx 1.0.2, LibreOffice (headless), Poppler. **No network. PowerPoint was not available.**
Regression suite: `python3 tests/run_tests.py` -> **15 PASS, 0 FAIL, 0 SKIP** (final run, v1.1). Tests 1-12 are the original brief; 13-15 were added in v1.1 after user feedback (below). Every test executes the real scripts on freshly generated files.

## Required tests (brief section 15)
| # | Test | Result | Evidence |
|---|---|---|---|
| 1 | five-slide deck | PASS | built, 0 validator errors, XSD validator passed |
| 2 | ten-slide deck | PASS | 10 layouts incl. image, timeline, chart, stats, comparison |
| 3 | Arabic RTL | PASS | presentation `rtl=1`, >=20 paragraphs `rtl="1"`, right aligned; render inspected |
| 4 | English | PASS | no RTL flags |
| 5 | data-heavy | PASS | stats, 4 chart types, native table, icons |
| 6 | charts + icons | PASS | 4 native charts **with embedded workbooks**, 4 icon images, 1 native table |
| 7 | transitions | PASS | 10 types (fade, push, wipe, split, cover, zoom, reveal, morph, vortex, dissolve) written, schema-valid, LibreOffice recognised the mappable ones |
| 8 | animations | PASS | 10 effects (appear, fade, fly, float, wipe, zoom, pulse, spin, exit-fade, exit-fly, path) written, schema-valid, LibreOffice parsed 110 animation nodes and mapped them to its own presets |
| 9 | edit existing PPTX | PASS | extract -> new theme -> rebuild; all original paragraphs preserved (`--preserve-from`) |
| 10 | modify one slide | PASS | rebuild: changed slide differs, other slides' XML identical; `replace-text` changed exactly one zip part |
| 11 | validation | PASS | accepts good decks; rejects bad animation target, non-zip, bad spec, unknown effect/transition with correct exit codes |
| 12 | PDF export | PASS | valid PDF, page count == slide count, PNGs + contact sheet |

## v1.1 additions (user feedback)
| # | Test | Result | Evidence |
|---|---|---|---|
| 13 | icon geometry across 16:9, 4:3, wide, Arabic RTL, six mixed libraries | PASS | all build clean; a deliberately shifted icon is caught as `off-centre` ERROR (the check can fail, not just pass) |
| 14 | icon tools | PASS | search + labelled sheet, Arabic keyword (فلوس -> wallet/banknote), `--verify`; an invented icon name fails the build before any file is written, with suggestions |
| 15 | fonts + design gate | PASS | `fonts.py pick` -> spec `fonts` -> Cairo/Tajawal in theme and slide XML, `_fonts.txt` install list written; `gate` fails on an empty project and passes once references, fonts and icon family are recorded |

What changed and why:
- **Hand-drawn icons removed.** The 6 SVGs I had drawn shipped with the skill; icons now come only from real libraries (verified by lint) or user-supplied SVG files.
- **Icon geometry.** Cause found: packs pad glyphs differently (same icon looked ~30% smaller in one pack), text beside icons was positioned by fixed boxes, and wrapped headings collided. Fix: padding trimmed + true aspect ratio, single placement function centred at 54% of the circle (mirror-aware), text stacks sized by estimated lines and shrunk to fit, shared heading height across process cards, plus validator checks (icon centred within 0.03 in, 40-70% of circle, inside card, no picture over text).
- **Google Fonts** catalog (17 Arabic, 20 Latin, 10 system-safe), `fonts.py`, spec-level `fonts`, automatic install list, preview warning.
- **Design gate** in `project_state.py`.

## Defects found by testing and fixed
1. PptxGenJS gave the slide-number placeholder the same shape id as a content shape (animation target ambiguity) -> repaired in `finish`.
2. Title placeholders lost their object names (title not animatable) -> renamed in `finish`.
3. Dangling `[Content_Types]` overrides and zip folder entries from PptxGenJS -> removed.
4. Chart data labels rounded 3.1 to 3; horizontal bar charts listed categories upside-down -> fixed.
5. Stats cards: label box overlapped the source line (caught by validator) -> fixed.
6. Arabic runs in lists/timeline/tables lacked `rtl` (caught by validator) -> fixed.
7. `split` transition rejected valid `in/out` direction -> fixed (found by test 7).
8. Several low-contrast text colours on dark backgrounds -> fixed.

## Feature status
**Implemented and tested:** spec-to-PPTX generation (15 layouts); native charts/tables; icons (react-icons packs + own SVG); themes (7) written into theme XML; 16:9/4:3/wide (16:9 exercised in the suite; 4:3 and wide build paths exist but were **not** rendered or inspected); Arabic RTL; speaker notes; sources/references slide; transitions (classic + p14 + Morph markup); animations (entrance/emphasis/exit/path, click/with/after sequencing, auto motion language); validation; rendering; PDF; inspection and slide diff; in-place text replace; delete/move; extract-and-redesign; project state, snapshots, restore, research ledger, references-slide generation.

**Partially supported / limited:**
- *Animation and transition playback* - structure is schema-valid and LibreOffice maps it, but it was never played in PowerPoint. Morph and p14 transitions rely on PowerPoint 2010+/2019+ and fall back to fade elsewhere; Morph needs matching objects on adjacent slides.
- *Arabic* - direction, alignment, mirroring and shaping verified in renders and XML; the preview used a fallback font (DejaVu Sans) because no Arabic font is installed, so real typeface appearance in PowerPoint is untested. Chart axes are not mirrored in RTL.
- *Edit/redesign of existing decks* - tested on decks generated by this skill. Third-party decks with masters, grouped shapes, SmartArt, custom animation or embedded fonts are only partly mapped (the extractor warns and does not carry them over).
- *Layout fitting* - overflow is a heuristic plus visual inspection; four example decks were rendered and inspected, not arbitrary content.
- *Images* - cover-cropped pictures (no PowerPoint crop handles); icons are PNG pictures, not vector shapes.
- *Canva* - the module (`references/CANVA.md`) is based on the real tool schemas found in the session (public-URL import only; no import of generated local files; Canva-generated designs are new designs, not conversions). **No Canva action was executed.** Fallback (import-ready PPTX + manual import steps) is what the skill actually produces.
- *Research engine* - procedure, claim ledger (`note add/check/refs`) and rules are implemented and tested; the web research itself is performed by Claude with its search/fetch tools and was **not exercised** in this build (scripts cannot browse; sandbox has no network). The ten research sites and ten design/icon sites are documented references, none were accessed here.

**Limits of the v1.1 safeguards (stated plainly):**
- The **design gate enforces that references, fonts and an icon family are *recorded*; it cannot prove the sites were actually consulted.** The rule to look is in SKILL.md; the gate makes skipping it visible and blocks the documented workflow.
- Only icon libraries bundled in react-icons (Lucide, Phosphor, Font Awesome free, Material, Feather, Bootstrap, Remix, Tabler, Ionicons, Ant, BoxIcons) can be picked automatically. Flaticon, Icons8, The Noun Project, Iconfinder and SVG Repo cannot be fetched (no network, per-icon licences); they are style references, or the user supplies the SVG.
- **Google Fonts could not be installed in the sandbox**, so previews/PDFs here substitute fonts; the catalog's `width_factor` values are estimates for overflow prediction, not measurements, and Google Font rendering in real PowerPoint was never observed. The catalog is a curated subset (47 entries), not all of Google Fonts; moods and pairings are editorial judgement.
- Icon text-fit uses estimated line counts; extremely long text is shrunk to the minimum size and flagged (`WARN ... may not fit`), not rewritten.
- Icon geometry was verified on the generated stress decks (16:9, 4:3, wide, Arabic); 4:3 and wide were checked by the validator and build, and 16:9 and Arabic by eye in renders.

**Not supported:** per-paragraph/per-series build animations, interactive triggers, custom easing, curved motion paths, audio/video timing, SmartArt, font embedding, gradient fills (use solid fills), slide duplication inside this skill (rebuild from spec instead), animation preview/playback.
