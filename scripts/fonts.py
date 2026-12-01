#!/usr/bin/env python3
"""Choose and audit fonts, with Google Fonts (https://fonts.google.com/) as the reference catalog.

Usage
  fonts.py list   [--lang ar|en] [--category sans|serif|kufi|naskh|display|rounded|condensed] [--source google|system]
  fonts.py pick   --mood corporate|modern|friendly|elegant|bold|technical|editorial|playful|geometric|safe
                  [--lang ar|en|both] [--json]       # recommended heading/body pair, ready for spec "fonts"
  fonts.py check  FAMILY [FAMILY ...]                # catalog entry, licence, install link, installed on THIS machine?
  fonts.py report DECK.pptx [--write FILE]           # fonts a deck uses -> which must be installed (with links)

Important: PPTX files do not embed fonts. A Google Font only renders if it is installed on the machine that opens
(or exports) the deck; otherwise PowerPoint substitutes another font and layouts shift. So: tell the user which
fonts to install (`report`), or choose the 'safe' pair (Arial/Calibri/Cambria: nothing to install).
The catalog (assets/fonts/font_catalog.json) is a curated subset, not the whole of Google Fonts; browse
https://fonts.google.com/?subset=arabic for more, then add the family to the catalog or use it by name (it will be
reported as 'not in catalog').
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

CATALOG = Path(__file__).resolve().parent.parent / "assets" / "fonts" / "font_catalog.json"


def load():
    return json.loads(CATALOG.read_text(encoding="utf-8"))


def installed_families() -> set[str] | None:
    if not shutil.which("fc-list"):
        return None
    out = subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True).stdout
    names = set()
    for line in out.splitlines():
        for part in line.split(","):
            names.add(part.strip().lower())
    return names


def classify(family: str, cat: dict) -> dict:
    for f in cat["fonts"]:
        if f["family"].lower() == family.lower():
            return {"family": f["family"], "kind": f["source"], "url": f["url"], "license": f["license"], "has_bold": f["has_bold"]}
    return {"family": family, "kind": "unknown", "url": None, "license": "unknown", "has_bold": None}


def deck_fonts(pptx: str) -> list[str]:
    seen: set[str] = set()
    with zipfile.ZipFile(pptx) as z:
        for n in z.namelist():
            if n.endswith(".xml") and n.startswith(("ppt/slides/", "ppt/theme/", "ppt/charts/", "ppt/slideLayouts/", "ppt/slideMasters/")):
                for m in re.finditer(rb'<a:(?:latin|cs)\s+typeface="([^"]+)"', z.read(n)):
                    t = m.group(1).decode("utf-8", "ignore")
                    if t and not t.startswith("+") and t != "Arial Unicode MS":
                        seen.add(t)
    return sorted(seen)


def status(pptx: str):
    cat, inst = load(), installed_families()
    rows = []
    for fam in deck_fonts(pptx):
        c = classify(fam, cat)
        c["installed_here"] = None if inst is None else (fam.lower() in inst)
        rows.append(c)
    return rows


def cmd_list(a):
    cat = load()
    for f in cat["fonts"]:
        if a.lang and ({"ar": "arabic", "en": "latin"}[a.lang] not in f["scripts"]):
            continue
        if a.category and f["category"] != a.category:
            continue
        if a.source and f["source"] != a.source:
            continue
        print(f"{f['family']:<24} {','.join(f['scripts']):<13} {f['category']:<12} {','.join(f['moods']):<30} {f['source']}")


def cmd_pick(a):
    cat = load()
    pair = next((p for p in cat["pairs"] if a.mood in p["moods"] or a.mood == p["id"]), None)
    if not pair:
        sys.exit(f"ERROR: unknown mood '{a.mood}'. Moods: " + ", ".join(sorted({m for p in cat['pairs'] for m in p['moods']})))
    out = {k: pair[k] for k in (("ar", "en") if a.lang == "both" else (a.lang,))}
    if a.json:
        print(json.dumps({"fonts": out}, ensure_ascii=False, indent=2))
        return
    print(f"pair '{pair['id']}' for mood '{a.mood}'  (paste into the spec as \"fonts\")")
    print(json.dumps({"fonts": out}, ensure_ascii=False))
    for lang, p in out.items():
        for role in ("head", "body"):
            c = classify(p[role], cat)
            how = "nothing to install (ships with Office)" if c["kind"] == "system" else f"install from {c['url']}"
            print(f"  {lang} {role:<4} {p[role]:<24} {how}")
    if pair["id"] != "safe":
        print("  Fonts are not embedded in the PPTX: install them on every presenting/exporting machine, or use mood 'safe'.")


def cmd_check(a):
    cat, inst = load(), installed_families()
    for fam in a.family:
        c = classify(fam, cat)
        here = "unknown (fc-list missing)" if inst is None else ("yes" if fam.lower() in inst else "NO")
        print(f"{c['family']}: {c['kind']}; licence: {c['license']}; bold style: {c['has_bold']}; installed on this machine: {here}")
        if c["url"]:
            print(f"   {c['url']}")
        if c["kind"] == "unknown":
            print("   not in the curated catalog: look it up at https://fonts.google.com/ and confirm it has Regular+Bold (and Arabic script if needed)")


def cmd_report(a):
    rows = status(a.pptx)
    lines = []
    need = [r for r in rows if r["kind"] != "system"]
    for r in rows:
        tag = {"system": "ships with Office", "google": "Google Font - must be installed", "unknown": "NOT in catalog - verify it is installed everywhere"}[r["kind"]]
        here = "" if r["installed_here"] is None else (" [installed here]" if r["installed_here"] else " [not installed here: previews use a substitute]")
        lines.append(f"{r['family']:<26} {tag}{here}" + (f"  {r['url']}" if r["url"] else ""))
    if need:
        lines.append("")
        lines.append("Install the fonts above (download from the link, install the .ttf/.otf files, restart PowerPoint) before opening or exporting this deck.")
        lines.append("PPTX does not embed fonts; without them PowerPoint substitutes a default font and text may reflow.")
    text = "\n".join(lines)
    print(text)
    if a.write:
        Path(a.write).write_text(text + "\n", encoding="utf-8")
        print(f"(written to {a.write})")


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    l = sub.add_parser("list"); l.add_argument("--lang", choices=["ar", "en"]); l.add_argument("--category"); l.add_argument("--source", choices=["google", "system"])
    p = sub.add_parser("pick"); p.add_argument("--mood", required=True); p.add_argument("--lang", default="both", choices=["ar", "en", "both"]); p.add_argument("--json", action="store_true")
    c = sub.add_parser("check"); c.add_argument("family", nargs="+")
    r = sub.add_parser("report"); r.add_argument("pptx"); r.add_argument("--write")
    a = ap.parse_args()
    if not CATALOG.exists():
        print(f"ERROR: catalog missing: {CATALOG}", file=sys.stderr)
        return 2
    if a.cmd == "report" and not Path(a.pptx).exists():
        print(f"ERROR: {a.pptx} not found", file=sys.stderr)
        return 2
    {"list": cmd_list, "pick": cmd_pick, "check": cmd_check, "report": cmd_report}[a.cmd](a)
    return 0


if __name__ == "__main__":
    sys.exit(main())
