#!/usr/bin/env python3
"""Read-only inspection of a .pptx: structure, shapes, text, motion, notes, RTL; and per-slide diffs.

Usage
  inspect_presentation.py deck.pptx [--slide N] [--json] [--text]
  inspect_presentation.py deck.pptx --diff other.pptx     # which slides differ (byte hash + normalised XML)

Reports per slide: layout name, shape names/types/positions, text, notes, transition, animation count,
pictures, charts, tables; deck-level: slide size, RTL flag, theme name/fonts, fonts used.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from apply_animations import describe_timing  # noqa: E402
from apply_transitions import describe as describe_transition  # noqa: E402
from pptx_zip import A, P, etree, shape_index, slide_order  # noqa: E402
from process_presentation import layout_name_for  # noqa: E402

EMU = 914400.0


def notes_text(z, part):
    rels = part.replace("slides/", "slides/_rels/") + ".rels"
    if rels not in z.namelist():
        return ""
    for r in etree.fromstring(z.read(rels)):
        if r.get("Type", "").endswith("/notesSlide"):
            n = "ppt/notesSlides/" + r.get("Target").split("/")[-1]
            root = etree.fromstring(z.read(n))
            for sp in root.iter(P + "sp"):
                ph = sp.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
                if ph is not None and ph.get("type") == "body":
                    return "\n".join("".join(t.text or "" for t in p.iter(A + "t")) for p in sp.iter(A + "p")).strip()
    return ""


def inspect(path):
    out = {"file": str(path), "slides": []}
    with zipfile.ZipFile(path) as z:
        pres = etree.fromstring(z.read("ppt/presentation.xml"))
        sz = pres.find(P + "sldSz")
        out["slide_size_in"] = [round(int(sz.get("cx")) / EMU, 3), round(int(sz.get("cy")) / EMU, 3)]
        out["rtl"] = pres.get("rtl") == "1"
        fonts, themes = set(), []
        for n in z.namelist():
            if re.match(r"ppt/theme/theme1\.xml$", n):
                t = etree.fromstring(z.read(n))
                themes.append({"name": t.get("name"), "major": t.find(".//" + A + "majorFont/" + A + "latin").get("typeface"),
                               "minor": t.find(".//" + A + "minorFont/" + A + "latin").get("typeface")})
        out["theme"] = themes[0] if themes else None
        for i, part in enumerate(slide_order(z), 1):
            root = etree.fromstring(z.read(part))
            idx = shape_index(root)
            by_id = {v[0]["id"]: k for k, v in idx.items()}
            shapes = []
            for name, items in idx.items():
                for it in items:
                    el = it["el"]
                    xf = el.find(P + "spPr/" + A + "xfrm") if it["tag"] != "graphicFrame" else el.find(P + "xfrm")
                    pos = None
                    if xf is not None and xf.find(A + "off") is not None:
                        o, e = xf.find(A + "off"), xf.find(A + "ext")
                        pos = [round(int(o.get("x")) / EMU, 2), round(int(o.get("y")) / EMU, 2), round(int(e.get("cx")) / EMU, 2), round(int(e.get("cy")) / EMU, 2)]
                    text = "\n".join("".join(t.text or "" for t in p.iter(A + "t")) for p in el.iter(A + "p")).strip() if it["tag"] == "sp" else ""
                    for r in el.iter(A + "latin"):
                        fonts.add(r.get("typeface"))
                    shapes.append({"id": it["id"], "name": name, "type": it["tag"], "pos_in": pos, "text": text})
            tbl = root.find(".//" + A + "tbl") is not None
            chart = root.find(".//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart") is not None
            out["slides"].append({
                "n": i, "layout": layout_name_for(z, part), "transition": describe_transition(root),
                "animations": len(describe_timing(root, by_id)), "has_table": tbl, "has_chart": chart,
                "pictures": sum(1 for s in shapes if s["type"] == "pic"), "notes": notes_text(z, part), "shapes": shapes})
        out["fonts_used"] = sorted(f for f in fonts if f and not f.startswith("+"))
    return out


def norm_xml(b):
    return etree.tostring(etree.fromstring(b), method="c14n")


def diff(a, b):
    res = []
    with zipfile.ZipFile(a) as za, zipfile.ZipFile(b) as zb:
        pa, pb = slide_order(za), slide_order(zb)
        for i in range(max(len(pa), len(pb))):
            if i >= len(pa) or i >= len(pb):
                res.append((i + 1, "only-in-" + ("second" if i >= len(pa) else "first")))
                continue
            x, y = za.read(pa[i]), zb.read(pb[i])
            if x == y:
                res.append((i + 1, "identical-bytes"))
            elif norm_xml(x) == norm_xml(y):
                res.append((i + 1, "identical-xml"))
            else:
                res.append((i + 1, "DIFFERENT"))
    return res


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx")
    ap.add_argument("--slide", type=int)
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--text", action="store_true", help="only print slide text")
    ap.add_argument("--diff")
    a = ap.parse_args()
    for f in [a.pptx] + ([a.diff] if a.diff else []):
        if not Path(f).exists():
            print(f"ERROR: {f} not found", file=sys.stderr)
            return 2
    try:
        if a.diff:
            for n, st in diff(a.pptx, a.diff):
                print(f"slide {n}: {st}")
            return 0
        info = inspect(a.pptx)
    except (zipfile.BadZipFile, KeyError, etree.XMLSyntaxError) as e:
        print(f"ERROR: cannot read deck ({e})", file=sys.stderr)
        return 2
    if a.slide:
        info["slides"] = [s for s in info["slides"] if s["n"] == a.slide]
    if a.json:
        print(json.dumps(info, indent=2, ensure_ascii=False))
        return 0
    if not a.text:
        print(f"{info['file']}: {len(info['slides'])} slides, {info['slide_size_in'][0]}x{info['slide_size_in'][1]} in, rtl={info['rtl']}, theme={info['theme']}")
        print(f"fonts: {', '.join(info['fonts_used'])}")
    for s in info["slides"]:
        if a.text:
            print(f"--- slide {s['n']}")
            print("\n".join(sh["text"] for sh in s["shapes"] if sh["text"]))
            continue
        print(f"\nslide {s['n']} [{s['layout']}] transition={s['transition']} animations={s['animations']} pics={s['pictures']} chart={s['has_chart']} table={s['has_table']}")
        for sh in s["shapes"]:
            t = sh["text"].replace("\n", " / ")[:60]
            print(f"   {sh['id']:>3} {sh['type']:<12} {sh['name']:<22} {sh['pos_in']} {t!r}" if t else f"   {sh['id']:>3} {sh['type']:<12} {sh['name']:<22} {sh['pos_in']}")
        if s["notes"]:
            print(f"   notes: {s['notes'][:80]!r}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
