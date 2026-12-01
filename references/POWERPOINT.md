# POWERPOINT: how files are produced, and what each library can and cannot do

## Architecture
| Layer | Tool | Why |
|---|---|---|
| Slide generation | **PptxGenJS** (Node) | native shapes, text, tables, **native charts with embedded workbooks**, masters/layouts, notes, RTL text option |
| Content/package processing | **Python** (`lxml`, `python-pptx`, `Pillow`) | extraction, replace-text, delete/move, validation, rendering |
| Native features the libraries lack | **Direct OOXML editing with lxml** (zip parts rewritten, all other parts copied byte-for-byte) | transitions, animations, theme colours, id repair |
| Validation/rendering | own validator + (optional) Claude pptx skill XSD validator + **LibreOffice** + **Poppler** | structural and visual proof |

## Capability matrix (tested in this skill)
| Feature | PptxGenJS | python-pptx | This skill |
|---|---|---|---|
| Text, shapes, images, tables | yes | yes | yes |
| Native charts (bar/line/area/pie/doughnut) | yes (+workbook) | yes | yes (via PptxGenJS) |
| Slide masters/layouts + title placeholders | partial (layouts only, one master) | read/use | yes (5 layouts) |
| Theme colours/fonts | fonts only | no | yes (finish step patches theme XML) |
| Speaker notes | yes | yes | yes |
| RTL | `rtlMode` text option + presentation flag | manual | yes |
| **Transitions** | **no** | **no** | **yes (OOXML, incl. p14, Morph)** |
| **Animations** | **no** | **no** | **yes (OOXML `<p:timing>`)** |
| Duplicate slides | no | no | use `add_slide.py` in the Claude pptx skill, or rebuild from spec |
| Gradient fills | no | yes | use solid fills/transparency |
| SmartArt, 3D, video timing | no | partial | unsupported |

Do not rely on python-pptx alone for motion: it has no animation or transition API.

## Known PptxGenJS defects this skill works around (verified)
1. Placeholder-filled text loses `objectName` -> `finish` renames title placeholders from their layout.
2. Slide-number placeholder id can collide with a content shape id -> `finish` renumbers duplicates (animations target by id).
3. Writes `[Content_Types]` overrides for non-existent `slideMaster2..N` -> `finish` removes them.
4. Writes zip folder entries (cloud editors can reject) -> removed.
5. Default chart label format rounds to integers -> generator sets `General` (or `chart.format`).
6. Hex colours must not have `#` or alpha; `transparency` is a separate option; shared option objects get mutated (generator builds fresh objects per call).
7. A negative shadow offset or `outEnd` labels on stacked bars corrupt the file (avoided).

## Formats
- 16:9 (10 x 5.625 in), 4:3 (10 x 7.5 in), wide (13.33 x 7.5 in): `meta.format`.
- PDF: `build_deck.py --pdf`, or `render_presentation.py deck.pptx --pdf-only` (LibreOffice). PDF has no motion. Fonts substitute if missing, so check the render.
- Images are cover-cropped with `sharp` before insertion (the picture is editable/replaceable, but PowerPoint's crop handles are not available). Charts remain native and editable; icons are PNG pictures.

## Fonts
Names are written into the file (theme major/minor + every run, including the complex-script `cs` face for Arabic); the viewer's machine must have them. Presets use Cambria/Calibri/Arial (nothing to install). Google Fonts picked via `fonts.py` must be installed by the user (`<deck>_fonts.txt` lists them with links). The skill never embeds fonts (PptxGenJS cannot, and PowerPoint only embeds on save from the desktop app: tell the user they can enable "Embed fonts in the file" there if the fonts allow it). To share without installing, export a PDF from a machine that has the fonts.

## Editing an existing PPTX (safe procedure)
1. `inspect_presentation.py in.pptx` (structure, names, text, motion).
2. Pick the least invasive tool: `replace-text` (one slide, byte-identical elsewhere) < motion scripts (touch only transition/timing) < spec rebuild (new deck, text preserved via `extract`).
3. Validate with `--preserve-from in.pptx` after any redesign.
4. If you delete an animated shape from a slide by hand, delete that slide's `<p:timing>` too.
5. Run the Claude pptx skill's `validate.py --original in.pptx` if available for template-derived decks.
Limits: extraction does not carry masters, custom shapes, SmartArt, grouped objects, existing animations or embedded fonts; redesigns replace the visual identity -> **approval checkpoint**.
