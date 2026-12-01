# DESIGN: system, rules and inspiration

## Contents
1. Principles 2. Layout grid 3. Typography 4. Colour 5. Hierarchy and density 6. Slide variety 7. Arabic 8. Inspiration sites 9. Avoid

## 1. Principles
One message per slide. A visual element on every slide (icon, chart, image, shape). Commit to one motif and one motion language and carry them across the deck. Pick a palette that belongs to *this* topic; one colour dominates (60-70%), one or two support, one accent.

## 2. Layout grid (what the generator uses)
16:9 = 10 x 5.625 in; 4:3 = 10 x 7.5 in; wide = 13.33 x 7.5 in. Margins 0.6 in. Title band y 0.4-1.2 in; content from y 1.45 in to 0.8 in above the bottom; footer/slide number at the bottom edge. Gaps between blocks 0.3-0.5 in. Keep >= 0.5 in from every slide edge (decorative circles excepted). Leave negative space: if a slide feels full, split it.

## 3. Typography and fonts (Google Fonts as the reference)
| Element | Size |
|---|---|
| Slide title | 32-44 pt bold (32 on content slides, 40-44 on title/section) |
| Section header | 18-24 pt bold |
| Body | 14-18 pt |
| Captions / sources | 10-12 pt muted (never below 10) |
| Big numbers | 36-72 pt |
Rules: left-align body (centre only titles and short callouts); max two font families (heading + body); `paraSpaceAfter` for list spacing; never shrink below the size table (cut words or split).

**Choosing fonts: https://fonts.google.com/** is the reference for both Arabic (filter "Arabic" script) and English. `assets/fonts/font_catalog.json` is a curated subset (17 Arabic, 20 Latin) with mood tags, pairings, Bold availability and licence; the tool picks from it:
```
python3 scripts/fonts.py pick --mood modern --lang ar        # e.g. Cairo (headings) + Tajawal (body)
python3 scripts/fonts.py pick --mood elegant --lang en       # Playfair Display + Lora
python3 scripts/fonts.py list --lang ar --category kufi
python3 scripts/fonts.py check Cairo "Some Font"            # in catalog? installed here? link
```
Put the result in the spec: `"fonts": {"ar": {"head": "Cairo", "body": "Tajawal"}, "en": {"head": "Montserrat", "body": "Open Sans"}}` (works with any preset theme). A deck uses the font set of its language (`meta.language`).
Moods: corporate (IBM Plex), modern (Cairo/Tajawal | Montserrat/Open Sans), friendly (Almarai | Nunito), elegant (Amiri/Naskh | Playfair/Lora), bold (Lalezar/Tajawal | Oswald/Source Sans 3), technical (Readex Pro/Noto Sans Arabic | Space Grotesk/Inter), editorial (Naskh | Merriweather/Lato), playful (Lemonada/Almarai | Poppins/DM Sans), geometric (Reem Kufi/Tajawal | Montserrat/Work Sans), safe (Arial | Cambria/Calibri).
Selection rules: match the mood of the subject and audience; heading and body from different but compatible families (or one family in two weights); body must be highly legible at 14 pt; choose families that have **Regular and Bold** styles (the catalog's `has_bold`; display faces like Lalezar and Bebas Neue are single-weight, use only for short headings and avoid bold on them); for Arabic prefer Naskh-style (Amiri, Noto Naskh) for long reading text and Kufi/geometric sans for headings and slides; check the Arabic glyph set on the font page.
**Google Fonts are not embedded in PPTX.** They render only where installed. Therefore: (1) ask the user once whether installing fonts is acceptable ("these 2 free fonts must be installed on any computer that opens or exports the deck"); if not, use mood `safe`; (2) every build writes `<deck>_fonts.txt` with install links - give it to the user; (3) previews and PDFs made here use substitutes if the fonts are not installed in the sandbox (the build warns), so spacing in PowerPoint can differ slightly: leave ~10% slack in text boxes; (4) for a font outside the catalog, find it on fonts.google.com, confirm Regular+Bold and (for Arabic) the Arabic subset, then use the exact family name; the report will mark it "not in catalog". Width factors in the catalog are estimates for overflow prediction only.

## 4. Colour
Presets in `assets/themes/`. Check contrast: body text >= 4.5:1, large text (>= 18 pt, or bold >= 14 pt) >= 3:1 - the validator checks explicit text colours against the fill or background beneath. Do not put light text on light backgrounds or dark on dark. Do not default to blue or to the same preset repeatedly. White (or the brand colour) background unless the user specifies; no beige by default. The `chart` array (6 colours) is also written to the theme's accent1-6.

## 5. Hierarchy and density
Clear focal point (title or big number), logical reading order (top-left to bottom-right; reversed horizontally in RTL), consistent density across similar slides. Titles sit at the same position on every content slide. Chart styling (fonts, colours, label sizes) is identical across charts in a deck.

## 6. Slide variety
Use the layout that fits the content (see `WORKFLOW.md` catalogue): title, section dividers, icon rows/grids, text+image, comparison, timeline, process, statistics, charts, tables, full-image, quote, conclusion, references. Do not repeat the same layout on consecutive slides. Dark title and conclusion with light content slides gives a sandwich structure.

## 7. Arabic (RTL)
- `meta.language: "ar"` sets the presentation `rtl` flag, paragraph `rtl="1"`, `lang="ar-SA"`, right alignment, mirrored x-positions (text columns, icon placement, arrows, chart/image side, timeline order, table column order), and "ضد" instead of "vs".
- Fonts: default `Arial` (ships with Office, has Arabic glyphs). Better options if the viewer has them: Tahoma, Segoe UI, Cairo, Tajawal, Noto Naskh Arabic. Set `theme.fonts.ar`. Only fonts installed on the viewer's machine render; PowerPoint substitutes otherwise.
- Arabic needs ~10% more width than the same Latin text; the overflow heuristic accounts for it. Avoid all-caps/letter-spacing (the generator disables letter-spacing for Arabic). Mixed Latin numerals and Arabic text: keep numbers LTR inside RTL paragraphs; decide between Western (0-9) and Eastern (٠-٩) digits and stay consistent.
- Check the render: the preview environment may lack a good Arabic font (it falls back to DejaVu Sans), so letter shapes can differ from what PowerPoint shows, but direction, alignment and mirroring are reliable.
- Mixed-language decks: set the deck language by the main language; Latin runs inside Arabic paragraphs stay LTR automatically.

## 8. Visual inspiration sites (study, do not copy)
Presentations: Pinterest https://www.pinterest.com/, Behance https://www.behance.net/, Dribbble https://dribbble.com/, Awwwards https://www.awwwards.com/, Slidesgo https://slidesgo.com/, SlideModel https://slidemodel.com/, SlidesCarnival https://www.slidescarnival.com/, Envato Elements https://elements.envato.com/, SlideShare https://www.slideshare.net/, Canva https://www.canva.com/.
**This step is mandatory, not optional.** How to use: search at least 2-3 of them for the deck's *subject* (via web search or image search); extract **principles** - palette logic, type pairing, grid, how data is framed, motif - into a short "design direction" note (3-5 lines) and record each reference with `project_state.py ref add --kind design --site <site> --query "<what you searched>" --takeaway "<the principle>"`. `project_state.py gate` fails until two design references, the fonts and the icon family are recorded. Never reproduce a layout, template or artwork; never claim you downloaded or used a specific template or asset unless you did and have the licence. Many of these sites are login/paywalled; if you cannot open a reference, say so and rely on the design system.

## 9. Avoid
Accent lines under titles; decorative colour bars/edge stripes; text-only slides; centred paragraphs; tiny text to fit more; random icons used as filler; mixed icon families; inconsistent spacing; titles ending with a period; shrinking below the size table (cut words or split instead).
