# ANIMATION: transitions and object animations

## What is real
`apply_transitions.py` and `apply_animations.py` write native OOXML (`<p:transition>`, `<p:timing>`), the same structures PowerPoint writes. They are verified by: schema validation (the Claude pptx skill's XSD validator when present), structural checks in `validate_presentation.py` (ids, targets, build list), and an independent parse by LibreOffice (round-trip to ODP shows recognised transition and animation presets). **Playback in PowerPoint itself is not available in the build environment.** Say so in the delivery summary.

## Motion principles
Motion must have a purpose: orient (transition between slides), sequence (reveal items in the order you will talk about them), or emphasise (one key number). One motion language per deck: one default transition (fade), one entrance (fade), one special effect (zoom for key numbers, wipe for charts/lines). No more than 8 reveal groups per slide (auto mode enforces). Never animate every object. Do not combine a flashy transition with animated content. Titles are not animated on content slides.
Triggers: `afterPrevious` (default; plays itself, good for unattended/PDF-less decks) or `onClick` (presenter controls the pace; better for live talks that tell a story step by step). Set `motion.trigger`.

## Transitions (`apply_transitions.py --catalog`)
Classic (plain `<p:transition>`): fade, push, wipe, cover, pull, split, zoom, blinds, checker, comb, randomBar, strips, wheel, circle, diamond, plus, wedge, dissolve, newsflash, cut, random.
PowerPoint 2010+ (`p14`, with a fade fallback in `mc:AlternateContent`): reveal, vortex, ripple, honeycomb, glitter, switch, flip, ferris, gallery, conveyor, pan, flash, prism, doors, window, warp, flythrough.
Morph (`p159`, PowerPoint 2019/365; fade fallback). Morph only *morphs* if consecutive slides contain matching objects (same names/content). Generated decks reuse names such as `title`, so titles morph, but layout-to-layout morphs are modest. Older PowerPoint, LibreOffice, Keynote and Google Slides show the fade fallback. If Morph matters, say so and test in PowerPoint.
Options: `duration` seconds (written as `p14:dur`, so wrapped in AlternateContent), `direction` (valid values per type; errors list them), `advance_after` seconds (auto-advance), `through_black` for fade.
Per-slide precedence: slide `transition` > `motion.by_layout` > `motion.transition` > default fade. `"none"` removes it.
CLI: `apply_transitions.py in out --type push --direction l --duration 0.6 --slides 2-5`; `--spec deck.json`; `--remove`; `--list`.

## Object animations (`apply_animations.py --catalog`)
| class | effects |
|---|---|
| entrance | appear, fade, fly (direction), float, wipe (direction), zoom |
| emphasis | pulse (grow/shrink and back), spin |
| exit | exit-fade, exit-fly (direction) |
| path | path (`dx`, `dy` as fractions of slide size) |
Controls: `trigger` onClick / withPrevious / afterPrevious; `duration`; `delay`; `direction` = side the object enters or leaves from (left/right/top/bottom). A target glob matching several shapes starts the first with the chosen trigger and the rest *with previous*, so a card with its icon and text moves as one.
Sequence = order of the entries (explicit) or numeric order of `reveal-N` groups (auto). Nesting follows PowerPoint: one outer node per click, one middle node per after-previous block with cumulative delay, effect nodes inside.
Auto mode (default when a slide has no `animations`): groups `hero-N`/`reveal-N[:role]`; role `stat` -> zoom, `chart`/`line` -> wipe (from the right in RTL), everything else fade; 0.1 s stagger. Disable per slide with `"animations": "none"` or deck-wide `motion.animations: "none"`.
Explicit example:
```json
"animations": [
  {"target": "reveal-1:text", "effect": "fly", "direction": "left", "trigger": "onClick"},
  {"target": "reveal-2:*", "effect": "zoom", "trigger": "afterPrevious", "duration": 0.6},
  {"target": "reveal-2:circle", "effect": "pulse", "trigger": "withPrevious"}
]
```
Existing decks: `inspect_presentation.py deck.pptx` lists shape names; target them by name, then run `apply_animations.py in out --spec motion.json` (spec only needs `slides: [{animations: [...]}, ...]` with one entry per slide). `--clear` removes animations.

## Known limits (state them when relevant)
- No chart-by-series/category build (charts animate as one object); no text build by paragraph (shapes animate whole); no triggers by clicking another object (interactive triggers); no audio/video timing; no custom easing curves; motion paths are straight lines.
- Elements of a deck produced elsewhere with complex timing are replaced when you apply animations to that slide; use `--slides` to limit scope, and snapshot first.
- Canva and Google Slides may drop or alter PowerPoint animations and transitions.
- Morph and p14 transitions fall back to fade outside current PowerPoint.
- `python-pptx` cannot write animations; this skill edits the XML directly with lxml.

## Debugging
`apply_animations.py deck.pptx --list`; `validate_presentation.py deck.pptx`; if PowerPoint offers to repair a file, the likely culprits are a targeted shape that was deleted afterwards (delete the slide's `<p:timing>` when you delete an animated shape) or duplicate shape ids (run `process_presentation.py finish` on raw PptxGenJS output).
