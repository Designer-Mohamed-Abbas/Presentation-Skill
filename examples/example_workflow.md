# Example workflow: "Make me a 6-slide Arabic deck about X, with animations"

1. **Intake (only missing items):** topic, audience, 6 slides, Arabic -> `meta.language: "ar"`. Duration unknown -> assume ~10 min; style unknown -> choose a theme.
2. **Project:** `python3 scripts/project_state.py --dir proj init --topic "X" --audience "..." --language ar --slides 6`
3. **Research** (facts needed): web search; open primaries; record each claim:
   `project_state.py --dir proj note add --claim "..." --title "..." --publisher "..." --url https://... --published 2025-01-01 --status verified`
   `project_state.py --dir proj note check` must be clean (or the claim relabelled).
3b. **Design sourcing:** look at 2+ design sites for the subject (`project_state.py ref add --kind design ...`); `python3 scripts/fonts.py pick --mood modern --lang ar` -> paste `"fonts"` into the spec, `set design.fonts "Cairo+Tajawal"`; `node scripts/find_icons.js "<keywords>" --packs lu --sheet icons.png`, look at the sheet, `--verify` the names, `set design.icon_family Lu`, `ref add --kind icon ...`; then `project_state.py --dir proj gate` must pass.
4. **Outline** (checkpoint only if the user asked): 1 title, 2 icon_rows (questions), 3 stats (verified figures), 4 chart, 5 timeline, 6 conclusion + references -> `set outline_approved true`.
5. **Spec:** write `proj/spec.json` (copy `examples/arabic_rtl.json` as a base). Put sources in `source` fields; `project_state.py note refs --out refs.json` for the references slide.
6. **Build:** `python3 scripts/build_deck.py proj/spec.json proj/out.pptx --render`
7. **Look** at `proj/out_render/slide-*.png`; fix overflow/contrast; rebuild.
8. **Snapshot:** `project_state.py --dir proj snapshot --deck proj/out.pptx --note "v1 approved"`
9. **Deliver:** file, `out_fonts.txt` (fonts to install), slide count, design direction, sources, motion summary, limitations (not played in PowerPoint; Arabic font substitution in preview).
10. **Revision "make slide 3 darker, change fonts":** edit slide 3 / theme fonts in the spec, rebuild, `inspect_presentation.py proj/revisions/rev_001/deck.pptx --diff proj/out.pptx` to confirm only intended slides changed, snapshot rev 2.
