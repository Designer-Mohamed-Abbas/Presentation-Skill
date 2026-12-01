#!/usr/bin/env python3
"""Deck-level operations on .pptx files: post-build finishing, restyling, extraction, edits.

Subcommands
  finish      IN OUT [--theme NAME|FILE.json]   name title placeholders, strip zip folder entries,
                                                write theme colours/fonts into the theme parts
  set-theme   IN OUT --theme NAME|FILE.json     recolour/re-font an existing deck's theme in place
  extract     IN [--out spec.json] [--media-dir DIR]
                                                turn an existing deck into a deck spec (text kept
                                                verbatim) so it can be redesigned with
                                                create_presentation.js
  replace-text IN OUT --find A --replace B [--slide N]
                                                edit text in place; every other part of the file stays
                                                byte-identical (only touched slides are rewritten)
  delete      IN OUT --slides 3,5               remove slides (python-pptx; parts are re-serialised)
  move        IN OUT --from 4 --to 2            reorder a slide
  list-themes                                   bundled theme presets

Theme names refer to assets/themes/*.json in this skill.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_zip import A, NS, P, R, etree, parse_slide_range, rewrite_package, serialize, slide_order  # noqa: E402

SKILL_DIR = Path(__file__).resolve().parent.parent
THEME_DIR = SKILL_DIR / "assets" / "themes"
LAYOUT_TITLE_NAME = {"M_TITLE": "hero-2", "M_SECTION": "hero-2", "M_IMAGE": "reveal-1:title", "M_CLOSING": "title"}


def load_theme(ref: str | None) -> dict:
    ref = ref or "teal-trust"
    p = Path(ref)
    if not p.exists():
        p = THEME_DIR / (ref + ".json")
    if not p.exists():
        names = ", ".join(sorted(x.stem for x in THEME_DIR.glob("*.json")))
        raise SystemExit(f"ERROR: unknown theme '{ref}'. Presets: {names}")
    return json.loads(p.read_text(encoding="utf-8"))


# ------------------------------------------------------------------ theme + finishing
def patch_theme_xml(data: bytes, theme: dict, rtl: bool) -> bytes:
    root = etree.fromstring(data)
    c = theme["colors"]
    chart = c.get("chart", [c["primary"], c["secondary"], c["accent"]] * 2)
    mapping = {"dk1": c["text"], "lt1": c["light"], "dk2": c["dark"], "lt2": c["soft"],
               "accent1": chart[0], "accent2": chart[1], "accent3": chart[2],
               "accent4": chart[3] if len(chart) > 3 else c["primary"],
               "accent5": chart[4] if len(chart) > 4 else c["secondary"],
               "accent6": chart[5] if len(chart) > 5 else c["accent"],
               "hlink": c["primary"], "folHlink": c["muted"]}
    scheme = root.find(".//" + A + "clrScheme")
    if scheme is not None:
        scheme.set("name", theme.get("name", "Custom"))
        for key, hexv in mapping.items():
            el = scheme.find(A + key)
            if el is None:
                el = etree.SubElement(scheme, A + key)
            for ch in list(el):
                el.remove(ch)
            etree.SubElement(el, A + "srgbClr").set("val", hexv.upper())
    fonts = theme["fonts"]["ar" if rtl else "en"]
    for tag, face in (("majorFont", fonts["head"]), ("minorFont", fonts["body"])):
        f = root.find(".//" + A + tag)
        if f is None:
            continue
        lat = f.find(A + "latin")
        if lat is not None:
            lat.set("typeface", face)
        if rtl:
            cs = f.find(A + "cs")
            if cs is not None:
                cs.set("typeface", face)
    root.set("name", theme.get("name", "Custom"))
    return serialize(root)


def is_rtl_deck(z: zipfile.ZipFile) -> bool:
    return etree.fromstring(z.read("ppt/presentation.xml")).get("rtl") == "1"


def layout_name_for(z: zipfile.ZipFile, slide_part: str) -> str:
    rels_name = slide_part.replace("slides/", "slides/_rels/") + ".rels"
    if rels_name not in z.namelist():
        return ""
    for rel in etree.fromstring(z.read(rels_name)):
        if rel.get("Type", "").endswith("/slideLayout"):
            tgt = rel.get("Target")
            part = "ppt/slideLayouts/" + tgt.split("/")[-1]
            if part in z.namelist():
                cs = etree.fromstring(z.read(part)).find(P + "cSld")
                return cs.get("name", "") if cs is not None else ""
    return ""


def fix_duplicate_ids(root) -> bool:
    """pptxgenjs can give the slide-number placeholder the same shape id as a content shape.
    Animations target shapes by id, so duplicates must be made unique (later duplicate is renumbered)."""
    nvs = list(root.iter(P + "cNvPr"))
    seen, changed = set(), False
    top = max((int(n.get("id")) for n in nvs), default=1)
    for n in nvs:
        i = n.get("id")
        if i in seen:
            top += 1
            n.set("id", str(top))
            changed = True
        seen.add(n.get("id"))
    return changed


def drop_dangling_overrides(z: zipfile.ZipFile) -> bytes | None:
    """Remove [Content_Types] Overrides that point at parts that do not exist (pptxgenjs writes
    slideMaster2..N overrides although it only emits one master)."""
    root = etree.fromstring(z.read("[Content_Types].xml"))
    names = set(z.namelist())
    bad = [o for o in root if o.tag.endswith("Override") and o.get("PartName").lstrip("/") not in names]
    for o in bad:
        root.remove(o)
    return serialize(root) if bad else None


def finish(src, dst, theme_ref=None):
    theme = load_theme(theme_ref)
    repl, log = {}, []
    with zipfile.ZipFile(src) as z:
        rtl = is_rtl_deck(z)
        dirs = {n for n in z.namelist() if n.endswith("/")}
        for part in slide_order(z):
            root = etree.fromstring(z.read(part))
            lname = layout_name_for(z, part)
            new_name = LAYOUT_TITLE_NAME.get(lname, "title")
            changed = fix_duplicate_ids(root)
            for sp in root.iter(P + "sp"):
                ph = sp.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
                if ph is not None and ph.get("type") == "title":
                    nv = sp.find(P + "nvSpPr/" + P + "cNvPr")
                    if nv.get("name") != new_name:
                        nv.set("name", new_name)
                        changed = True
            if changed:
                repl[part] = serialize(root)
        ct = drop_dangling_overrides(z)
        if ct:
            repl["[Content_Types].xml"] = ct
        for name in z.namelist():
            if re.match(r"ppt/theme/theme\d+\.xml$", name):
                repl[name] = patch_theme_xml(z.read(name), theme, rtl)
    rewrite_package(src, dst, repl, removals=dirs)
    log.append(f"finished: titles named, theme '{theme['name']}' applied, {len(dirs)} zip folder entries removed")
    return log


# ------------------------------------------------------------------ text replace
def replace_text(src, dst, find, repl_with, slide=None):
    count_by_slide, repl = {}, {}
    with zipfile.ZipFile(src) as z:
        parts = slide_order(z)
        targets = set(parse_slide_range(str(slide), len(parts))) if slide else set(range(1, len(parts) + 1))
        for i, part in enumerate(parts, 1):
            if i not in targets:
                continue
            root = etree.fromstring(z.read(part))
            n = 0
            for para in root.iter(A + "p"):
                runs = [t for t in para.iter(A + "t")]
                for t in runs:  # fast path: inside one run (keeps all run formatting)
                    if t.text and find in t.text:
                        n += t.text.count(find)
                        t.text = t.text.replace(find, repl_with)
                joined = "".join(t.text or "" for t in runs)
                if find in joined and runs:  # text split across runs: collapse into first run of the paragraph
                    n += joined.count(find)
                    runs[0].text = joined.replace(find, repl_with)
                    for t in runs[1:]:
                        t.text = ""
            if n:
                repl[part] = serialize(root)
                count_by_slide[i] = n
    rewrite_package(src, dst, repl)
    return count_by_slide


# ------------------------------------------------------------------ delete / move (python-pptx)
def _need_pptx():
    try:
        from pptx import Presentation
        return Presentation
    except ImportError:
        raise SystemExit("Missing dependency: python-pptx  ->  pip install python-pptx")


def delete_slides(src, dst, spec):
    Presentation = _need_pptx()
    prs = Presentation(src)
    ids = prs.slides._sldIdLst
    gone = parse_slide_range(spec, len(ids))
    for n in sorted(gone, reverse=True):
        sld = list(ids)[n - 1]
        prs.part.drop_rel(sld.rId)
        ids.remove(sld)
    prs.save(dst)
    return gone


def move_slide(src, dst, frm, to):
    Presentation = _need_pptx()
    prs = Presentation(src)
    ids = prs.slides._sldIdLst
    items = list(ids)
    if not (1 <= frm <= len(items) and 1 <= to <= len(items)):
        raise SystemExit(f"ERROR: slide numbers must be within 1..{len(items)}")
    el = items[frm - 1]
    ids.remove(el)
    ids.insert(to - 1, el)
    prs.save(dst)


# ------------------------------------------------------------------ extract
def _arabic_ratio(text: str) -> float:
    letters = [ch for ch in text if ch.isalpha()]
    return sum("\u0600" <= ch <= "\u06ff" for ch in letters) / len(letters) if letters else 0


def extract(src, out_json, media_dir):
    Presentation = _need_pptx()
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    prs = Presentation(src)
    media = Path(media_dir)
    slides, warnings, alltext = [], [], []
    for n, slide in enumerate(prs.slides, 1):
        title, paras, table, chart, pics = None, [], None, None, []
        for shp in slide.shapes:
            if shp.has_text_frame and shp.text_frame.text.strip():
                lines = [p.text.strip() for p in shp.text_frame.paragraphs if p.text.strip()]
                is_title = slide.shapes.title is not None and shp.shape_id == slide.shapes.title.shape_id
                if is_title and title is None:
                    title = " ".join(lines)
                else:
                    paras.extend(lines)
            elif getattr(shp, "has_table", False) and shp.has_table:
                rows = [[c.text.strip() for c in r.cells] for r in shp.table.rows]
                table = {"columns": rows[0], "rows": rows[1:]}
            elif getattr(shp, "has_chart", False) and shp.has_chart:
                ch = shp.chart
                try:
                    plot = ch.plots[0]
                    chart = {"type": "pie" if "PIE" in str(ch.chart_type) else ("line" if "LINE" in str(ch.chart_type) else "bar"),
                             "labels": [str(c) for c in plot.categories],
                             "series": [{"name": s.name, "values": list(s.values)} for s in plot.series]}
                except Exception as e:  # noqa: BLE001
                    warnings.append(f"slide {n}: chart could not be read ({e}); skipped")
            elif shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                media.mkdir(parents=True, exist_ok=True)
                f = media / f"slide{n}_{len(pics) + 1}.{shp.image.ext}"
                f.write_bytes(shp.image.blob)
                pics.append(str(f))
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        if title is None and paras:
            title = paras.pop(0)
            warnings.append(f"slide {n}: no title placeholder; first text line used as title")
        alltext.append(" ".join([title or ""] + paras))
        s: dict = {"_source_slide": n}
        if n == 1 and not table and not chart and not pics:
            s.update({"layout": "title", "title": title or "Untitled"})
            for key, val in zip(("subtitle", "author", "date"), paras):
                s[key] = val
            if len(paras) > 3:
                warnings.append(f"slide {n}: {len(paras) - 3} extra title-slide lines not mapped; kept in notes")
                notes = (notes + "\n" if notes else "") + "\n".join(paras[3:])
        elif table:
            s.update({"layout": "table", "title": title or "Table", **table})
        elif chart:
            s.update({"layout": "chart", "title": title or "Chart", "chart": chart})
            if paras:
                s["bullets"] = paras
        elif pics and paras:
            s.update({"layout": "text_image", "title": title or "", "bullets": paras, "image": pics[0]})
        elif paras:
            s.update({"layout": "bullets", "title": title or "", "bullets": paras})
        else:
            s.update({"layout": "section", "title": title or f"Slide {n}"})
        if notes:
            s["notes"] = notes
        slides.append(s)
    ar = _arabic_ratio(" ".join(alltext)) > 0.4
    spec = {"meta": {"title": slides[0].get("title", "Presentation") if slides else "Presentation",
                     "language": "ar" if ar else "en", "format": "16:9"},
            "theme": "teal-trust", "slides": slides, "_extract_warnings": warnings}
    Path(out_json).write_text(json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8")
    return spec, warnings


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    f = sub.add_parser("finish"); f.add_argument("input"); f.add_argument("output"); f.add_argument("--theme")
    t = sub.add_parser("set-theme"); t.add_argument("input"); t.add_argument("output"); t.add_argument("--theme", required=True)
    e = sub.add_parser("extract"); e.add_argument("input"); e.add_argument("--out", default="extracted_spec.json"); e.add_argument("--media-dir", default="extracted_media")
    r = sub.add_parser("replace-text"); r.add_argument("input"); r.add_argument("output"); r.add_argument("--find", required=True); r.add_argument("--replace", required=True); r.add_argument("--slide", type=int)
    d = sub.add_parser("delete"); d.add_argument("input"); d.add_argument("output"); d.add_argument("--slides", required=True)
    m = sub.add_parser("move"); m.add_argument("input"); m.add_argument("output"); m.add_argument("--from", dest="frm", type=int, required=True); m.add_argument("--to", type=int, required=True)
    sub.add_parser("list-themes")
    a = ap.parse_args()
    try:
        if a.cmd == "list-themes":
            for p in sorted(THEME_DIR.glob("*.json")):
                print(f"{p.stem:20s} {json.loads(p.read_text())['name']}")
            return 0
        if not Path(a.input).exists():
            print(f"ERROR: {a.input} not found", file=sys.stderr)
            return 2
        if a.cmd in ("finish", "set-theme"):
            print("\n".join(finish(a.input, a.output, a.theme)))
        elif a.cmd == "extract":
            spec, w = extract(a.input, a.out, a.media_dir)
            print(f"extracted {len(spec['slides'])} slides -> {a.out}")
            for x in w:
                print("WARN ", x)
        elif a.cmd == "replace-text":
            c = replace_text(a.input, a.output, a.find, a.replace, a.slide)
            print(f"replaced {sum(c.values())} occurrence(s) on slides {sorted(c)}" if c else "no occurrences found; file copied unchanged")
            if not c:
                import shutil
                shutil.copyfile(a.input, a.output)
        elif a.cmd == "delete":
            print(f"deleted slides {delete_slides(a.input, a.output, a.slides)}")
        elif a.cmd == "move":
            move_slide(a.input, a.output, a.frm, a.to)
            print(f"moved slide {a.frm} -> position {a.to}")
    except (zipfile.BadZipFile, KeyError) as e:
        print(f"ERROR: not a valid .pptx ({e})", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
