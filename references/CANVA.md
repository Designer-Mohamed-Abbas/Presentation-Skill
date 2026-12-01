# CANVA module

## Principle
Never pretend a Canva connection exists; never claim an import or export succeeded without the tool's confirmation. This module is a decision procedure, not an automation.

## 1. Detect
Look at the session's tool list (or `tool_search` for "canva"). Report exactly what is present. Tools seen when this skill was built (names may change - always re-discover):
| Tool | What its schema says | Use here |
|---|---|---|
| `import-design-from-url` | converts a **public HTTPS URL** (PDF, PowerPoint, etc.) into a Canva design; forbids local/private/generated files and forbids uploading a file to third-party hosting to manufacture a URL | only if the user already has the PPTX at a public HTTPS URL they control |
| `create-upload-url` | returns a single-use URL; the **raw bytes must be POSTed** to it | needs outbound HTTP from the sandbox; uploads an *asset*, it does not convert a PPTX into an editable design; unusable if network is disabled |
| `upload-asset-from-url` | imports media from a public URL | images/logos only |
| `export-design` | exports an existing **Canva** design (incl. PPTX/PDF) | the reverse direction; for round-trips |
| `create-design`, `generate-design*`, `request-outline-review`, `search-designs`, `generate-image` ... | Canva generates its own design from a brief/outline | third-party app tools: need the user's opt-in; they **create a new Canva design, they do not import our PPTX** and will not reproduce its layout |
Check `tool_search` output and the tool descriptions each time; do not rely on this table.

## 2. Choose a route
- **User wants Canva's own designer to make the deck from our content**: with opt-in, pass the approved outline (titles, bullets) to Canva's creation tool. Tell the user it is a new Canva design, not a conversion; look and animations will differ.
- **User wants *this* deck editable in Canva** (default): deliver the PPTX built by this skill and explain the manual import. Do not attempt URL import with a generated file.
- Any tool that acts on the user's Canva account (create, upload, import) is an **approval checkpoint**: say what will be sent, then ask.

## 3. Import-ready PPTX
`build_deck.py spec.json out.pptx` already yields a Canva-friendly file: native text and shapes, standard fonts, pictures embedded. For best fidelity: use safe fonts (Arial/Calibri; Canva substitutes unknown fonts), avoid p14/Morph transitions, expect icons as images, charts may or may not import as editable Canva charts (verify after import), and keep one text box per idea.
Manual import: Canva -> Create a design (or Home) -> **Upload / Import files** -> choose the .pptx -> open the resulting design -> check every slide. (Menu labels vary by Canva version and plan; verify in the UI.)

## 4. Warn the user
- PowerPoint **animations and transitions may not transfer** to Canva identically (often dropped or replaced by Canva's own animation presets).
- Text may reflow if the font is substituted; RTL/Arabic layout needs checking after import.
- Embedded workbooks of native charts may not survive; verify chart editability.
- After import, re-apply motion inside Canva if needed.

## 5. Confirm results
Report only what a tool returned (design id / link). If a call fails or returns nothing, say so and fall back to the manual import. Tested status in this build: tool discovery only; **no Canva call was executed** (no account actions were taken, and the sandbox has no network), so the integration route is documented, not exercised.
