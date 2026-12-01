# ICONS

## The rule
**Icons are never invented.** Do not write SVG paths, do not describe an icon and hope, do not "generate" an icon. Every icon is either (a) a named glyph from a real library that the tools can verify, or (b) an SVG file the **user supplied** (their own or one they downloaded and are licensed to use). Anything else is a defect: hand-made icons come out lopsided, inconsistent in stroke, and subtly wrong.

## Workflow (do all four steps; the gate in `project_state.py` records them)
1. **Search a real library.** Pick ONE family for the whole deck (default Lucide `Lu`: outline, clean, ISC licence; Phosphor `Pi` for a friendlier look, with weight variants such as `PiXxxFill`/`PiXxxBold`).
   `node scripts/find_icons.js "growth chart" --packs lu --limit 16 --sheet icons.png`
   Arabic or English keywords work (`"فلوس"`, `"team"`); keywords are mapped to synonyms.
2. **Look.** Open `icons.png`. Choose the glyph whose picture matches the idea. Do not choose by name alone. One icon per idea; not decoration.
3. **Verify.** `node scripts/find_icons.js --verify LuTrendingUp LuWallet ...` (exit 1 on any non-existent name, with "did you mean"). The build also fails lint on unknown names; it never silently leaves an empty circle.
4. **Record.** `project_state.py set design.icon_family Lu` and `ref add --kind icon --site lucide --query "<keywords>" --takeaway "<what you picked and why>"`.
Spec use: any field named `icon` (`icon_rows` items, `process` steps, `comparison` sides, `bullets`): `"icon": "LuTrendingUp"`.

## Libraries you can pick from offline (via react-icons; run `find_icons.js --packs-list`)
| Prefix | Library | Licence (verify at the react-icons repo before redistributing) |
|---|---|---|
| `Lu` | Lucide https://lucide.dev/icons/ | ISC |
| `Pi` | Phosphor https://phosphoricons.com/ | MIT |
| `Fa` | Font Awesome free https://fontawesome.com/icons | CC BY 4.0 (**attribution required**) |
| `Md` | Google Material https://fonts.google.com/icons | Apache-2.0 |
| `Fi` `Bs` `Ri` `Tb` `Io` `Ai` `Bi` | Feather, Bootstrap, Remix, Tabler, Ionicons 5, Ant Design, BoxIcons | MIT / Apache-2.0 / BoxIcons CC BY 4.0 |
Lucide, Phosphor, Font Awesome and Material are four of the ten requested reference libraries, and Iconify's open sets are largely the same families, so most icon needs are met without leaving the sandbox.

## The other reference sites
Flaticon https://www.flaticon.com/ | Icons8 https://icons8.com/ | The Noun Project https://thenounproject.com/ | Iconfinder https://www.iconfinder.com/ | SVG Repo https://www.svgrepo.com/ | Iconify https://iconify.design/
These cannot be downloaded from inside the sandbox (no network) and most have per-icon terms and attribution rules. Use them to **study style** (stroke weight, fill vs outline, how competitors pair icons with text) through web/image search and record the takeaway. If the user wants a specific icon from them, they download it and give you the SVG file; then use `"icon": "path/to/file.svg"` and note its licence. Never claim an icon was downloaded unless the file exists.

## Geometry (why placement stays correct)
- `icon_lib.js` renders each glyph large, **trims its transparent padding**, and records the true aspect ratio. Packs pad glyphs differently; without trimming the same icon looks 30% smaller in one pack than another.
- Every icon is centred exactly in its circle at 54% of the circle's diameter (wide/tall glyphs keep their aspect ratio inside that box). Mirroring for Arabic is done in one place (`circleIcon`).
- Text beside an icon is sized by estimated line count, shrunk to fit, and centred against the icon; card rows use a shared heading height so bodies line up.
- The validator fails (ERROR) if an icon is off-centre by > 0.03 in, outside 40-70% of its circle, outside its card, or overlapping text. If it passes but a slide looks wrong, render and look; then shorten the text (estimates can be off).
- Layout limits: `icon_rows` 2-6 items (4+ use a 2-column grid), `process` 3-5 steps; keep headings under ~35 characters and descriptions under ~90.

## Other rules
Consistent family and stroke weight within a deck (lint warns if packs are mixed). Icons are PNG pictures with alt text, not vector shapes: recolouring means rebuilding. The six hand-drawn SVGs that shipped in v1.0 were removed for the reasons above.
