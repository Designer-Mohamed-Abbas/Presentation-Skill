#!/usr/bin/env python3
"""Validate a .pptx: package integrity, layout geometry, fonts, contrast, transitions, animations, RTL.

Usage
  validate_presentation.py deck.pptx [--spec spec.json] [--preserve-from ORIGINAL.pptx]
                           [--rtl] [--json] [--no-schema] [--strict]

Checks (ERROR fails the run, WARN is advisory; --strict promotes WARN to ERROR)
  package   zip integrity, folder entries, well-formed XML, relationship targets, content types,
            python-pptx can open it, optional XSD pass via the Claude pptx skill's validator if found
  icons     each icon centred in its circle (40-70% of it), inside its card, no picture over text
  layout    shapes outside the slide, overlapping text boxes, explicit font size < 10pt (< 12pt warns),
            heuristic text-overflow estimate, low text/background contrast, empty placeholders
  motion    every transition element is known/well-formed; every animation target exists on its slide;
            cTn ids unique; build list references exist
  rtl       Arabic text in an RTL deck must carry paragraph rtl="1"
  content   (with --spec) every spec slide present, titles preserved; leftover placeholder text; URL syntax;
            (with --preserve-from) original paragraphs still present after a redesign
What it cannot do: judge visual taste, prove PowerPoint will not offer a repair, or play animations.
Render and look (render_presentation.py) before delivery.
"""
from __future__ import annotations

import argparse
import json
import math
import os
import re
import subprocess
import sys
import zipfile
from pathlib import Path, PurePosixPath

sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_zip import A, MC, NS, P, R, etree, slide_order  # noqa: E402

EMU = 914400.0
KNOWN_TR = {"blinds", "checker", "circle", "dissolve", "comb", "cover", "cut", "diamond", "fade", "newsflash", "plus",
            "pull", "push", "random", "randomBar", "split", "strips", "wedge", "wheel", "wipe", "zoom"}
KNOWN_P14 = {"vortex", "switch", "flip", "ripple", "honeycomb", "prism", "doors", "window", "ferris", "gallery",
             "conveyor", "pan", "glitter", "warp", "flythrough", "flash", "shred", "reveal", "wheelReverse"}
SCHEMA_VALIDATORS = [os.environ.get("PRESENTATION_SCHEMA_VALIDATOR", ""), "/mnt/skills/public/pptx/scripts/office/validate.py"]


class Report:
    def __init__(self, strict=False):
        self.items, self.strict = [], strict

    def add(self, level, area, msg, slide=None):
        if self.strict and level == "WARN":
            level = "ERROR"
        self.items.append({"level": level, "area": area, "slide": slide, "msg": msg})

    def count(self, level):
        return sum(1 for i in self.items if i["level"] == level)


def lum(hexv):
    def ch(c):
        c /= 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (int(hexv[i:i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def contrast(a, b):
    la, lb = lum(a), lum(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def xfrm(el):
    x = el.find(P + "spPr/" + A + "xfrm") if el.tag != P + "graphicFrame" else el.find(P + "xfrm")
    if x is None:
        return None
    off, ext = x.find(A + "off"), x.find(A + "ext")
    if off is None or ext is None:
        return None
    return (int(off.get("x")) / EMU, int(off.get("y")) / EMU, int(ext.get("cx")) / EMU, int(ext.get("cy")) / EMU)


def shape_text(el):
    return "\n".join("".join(t.text or "" for t in p.iter(A + "t")) for p in el.iter(A + "p")).strip()


def part_rels(z, part):
    rel_name = str(PurePosixPath(part).parent / "_rels" / (PurePosixPath(part).name + ".rels"))
    return etree.fromstring(z.read(rel_name)) if rel_name in z.namelist() else None


def layout_root(z, slide_part):
    rels = part_rels(z, slide_part)
    if rels is None:
        return None
    for r in rels:
        if r.get("Type", "").endswith("/slideLayout"):
            return etree.fromstring(z.read("ppt/slideLayouts/" + r.get("Target").split("/")[-1]))
    return None


def bg_color(root):
    sf = root.find(".//" + P + "bg/" + P + "bgPr/" + A + "solidFill/" + A + "srgbClr")
    return sf.get("val") if sf is not None else None


# --------------------------------------------------------------------------------- checks
def check_package(z, path, rep):
    bad = z.testzip()
    if bad:
        rep.add("ERROR", "package", f"corrupt zip entry: {bad}")
    folders = [n for n in z.namelist() if n.endswith("/")]
    if folders:
        rep.add("WARN", "package", f"{len(folders)} folder entries in zip (can fail in cloud editors); run process_presentation.py finish")
    for req in ("[Content_Types].xml", "ppt/presentation.xml", "_rels/.rels"):
        if req not in z.namelist():
            rep.add("ERROR", "package", f"missing required part {req}")
    names = set(z.namelist())
    for n in names:
        if n.endswith((".xml", ".rels")):
            try:
                etree.fromstring(z.read(n))
            except etree.XMLSyntaxError as e:
                rep.add("ERROR", "package", f"{n}: malformed XML ({e})")
    for n in names:
        if n.endswith(".rels"):
            base = PurePosixPath(n).parent.parent
            for r in etree.fromstring(z.read(n)):
                if r.get("TargetMode") == "External":
                    continue
                t = r.get("Target")
                tgt = str(PurePosixPath(t.lstrip("/"))) if t.startswith("/") else os.path.normpath(str(base / t)).replace("\\", "/")
                if tgt not in names:
                    rep.add("ERROR", "package", f"{n}: relationship target missing: {t}")
    ct = etree.fromstring(z.read("[Content_Types].xml"))
    defaults = {d.get("Extension").lower() for d in ct if d.tag.endswith("Default")}
    overrides = {o.get("PartName").lstrip("/") for o in ct if o.tag.endswith("Override")}
    for n in names:
        if n.endswith("/") or n == "[Content_Types].xml":
            continue
        if n not in overrides and n.rsplit(".", 1)[-1].lower() not in defaults:
            rep.add("ERROR", "package", f"no content type for part {n}")
    for o in overrides:
        if o not in names:
            rep.add("ERROR", "package", f"content-type override for missing part {o}")
    try:
        from pptx import Presentation
        Presentation(path)
    except ImportError:
        rep.add("WARN", "package", "python-pptx not installed; open-test skipped")
    except Exception as e:  # noqa: BLE001
        rep.add("ERROR", "package", f"python-pptx cannot open the file: {e}")


def run_schema(path, rep):
    for v in SCHEMA_VALIDATORS:
        if v and Path(v).exists():
            r = subprocess.run([sys.executable, v, path], capture_output=True, text=True)
            out = (r.stdout + r.stderr)
            if "PASSED" in out and r.returncode == 0:
                rep.add("INFO", "schema", "XSD/structure validator passed")
            else:
                rep.add("ERROR", "schema", "XSD validator reported problems: " + out.strip()[-600:])
            return
    rep.add("INFO", "schema", "no XSD validator found; schema validation skipped (set PRESENTATION_SCHEMA_VALIDATOR)")


def check_slide(z, idx, part, sw, sh, rep, rtl_deck):
    root = etree.fromstring(z.read(part))
    lay = layout_root(z, part)
    lay_xf = {}
    if lay is not None:
        for sp in lay.iter(P + "sp"):
            ph = sp.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
            if ph is not None and xfrm(sp):
                lay_xf[ph.get("type")] = xfrm(sp)
    bg = bg_color(root) or (bg_color(lay) if lay is not None else None) or "FFFFFF"
    boxes = []  # (name, bbox, has_text, fill)
    ids, names_seen = set(), {}
    for el in root.iter(P + "sp", P + "pic", P + "graphicFrame", P + "cxnSp"):
        nv = el.find(".//" + P + "cNvPr")
        name = nv.get("name", "") if nv is not None else ""
        sid = nv.get("id") if nv is not None else None
        if sid in ids:
            rep.add("ERROR", "layout", f"duplicate shape id {sid}", idx)
        ids.add(sid)
        box = xfrm(el)
        ph = el.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
        if box is None and ph is not None:
            box = lay_xf.get(ph.get("type"))
        text = shape_text(el) if el.tag == P + "sp" else ""
        if ph is not None and not text and el.tag == P + "sp":
            rep.add("WARN", "layout", f"empty placeholder '{name}'", idx)
        fill = el.find(P + "spPr/" + A + "solidFill/" + A + "srgbClr")
        transp = el.find(P + "spPr/" + A + "solidFill/" + A + "srgbClr/" + A + "alpha")
        boxes.append((name, box, bool(text), fill.get("val") if fill is not None and transp is None else None, el, text))
        if box is None:
            continue
        x, y, w, h = box
        decor = name.startswith(("decor", "bg-"))
        if not decor and (x < -0.02 or y < -0.02 or x + w > sw + 0.02 or y + h > sh + 0.02):
            rep.add("ERROR", "layout", f"'{name}' extends outside the slide ({x:.2f},{y:.2f} {w:.2f}x{h:.2f} in)", idx)
        if text and el.tag == P + "sp":
            for r_ in el.iter(A + "rPr"):
                sz = r_.get("sz")
                if sz and int(sz) < 1000:
                    rep.add("ERROR", "layout", f"'{name}' has {int(sz) / 100:g}pt text (minimum 10pt)", idx)
                    break
                if sz and int(sz) < 1200 and not name.startswith(("source", "caption")) and ":src" not in name:
                    rep.add("WARN", "layout", f"'{name}' has {int(sz) / 100:g}pt text; below 12pt is hard to read when presented", idx)
                    break
            # heuristic overflow
            need = 0.0
            wide = 0.52 if not rtl_deck else 0.58
            for p_ in el.iter(A + "p"):
                s = "".join(t.text or "" for t in p_.iter(A + "t"))
                szs = [int(r_.get("sz")) for r_ in p_.iter(A + "rPr") if r_.get("sz")]
                pt = (max(szs) / 100) if szs else 18
                lines = max(1, math.ceil(len(s) * pt * wide / 72 / max(w - 0.1, 0.3)))
                need += lines * pt * 1.2 / 72 + 0.02
            if need > h * 1.12 + 0.05 and need > 0.4:
                rep.add("WARN", "layout", f"'{name}' text may overflow its box (needs ~{need:.2f} in, box {h:.2f} in)", idx)
            # contrast against nearest filled shape underneath, else slide background
            cx, cy = x + w / 2, y + h / 2
            under = bg
            for (n2, b2, t2, f2, el2, _tx) in boxes[:-1]:
                if b2 and f2 and b2[0] <= cx <= b2[0] + b2[2] and b2[1] <= cy <= b2[1] + b2[3]:
                    under = f2
            for r_ in el.iter(A + "rPr"):
                c = r_.find(A + "solidFill/" + A + "srgbClr")
                if c is not None:
                    ratio = contrast(c.get("val"), under)
                    szv = int(r_.get("sz", "1800")); big = szv >= 1800 or (r_.get("b") == "1" and szv >= 1400)  # WCAG large text
                    if ratio < (3.0 if big else 4.5):
                        rep.add("WARN", "contrast", f"'{name}' text #{c.get('val')} on #{under} has contrast {ratio:.1f}:1", idx)
                    break
    # overlapping text boxes
    tb = [(n, b, t) for (n, b, ht, f, el, t) in boxes if b and ht and el.tag == P + "sp"]
    for i in range(len(tb)):
        for j in range(i + 1, len(tb)):
            (n1, a, t1), (n2, b, t2) = tb[i], tb[j]
            ox = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
            oy = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
            if ox > 0.05 and oy > 0.05:
                frac = ox * oy / max(min(a[2] * a[3], b[2] * b[3]), 1e-6)
                if frac > 0.2:
                    rep.add("ERROR", "layout", f"text boxes '{n1}' and '{n2}' overlap ({frac:.0%} of the smaller)", idx)
    # icon geometry: each ':icon' must sit centred in its ':circle', at a sensible size, inside its ':card',
    # and no picture may cover text
    groups: dict = {}
    for (name, box, _ht, _f, el_, _t) in boxes:
        if box and ":" in name:
            g, role = name.split(":", 1)
            groups.setdefault(g, {})[role] = box
    for g, parts in groups.items():
        ic, ci, cd = parts.get("icon"), parts.get("circle"), parts.get("card")
        if ic and ci:
            dx = (ic[0] + ic[2] / 2) - (ci[0] + ci[2] / 2)
            dy = (ic[1] + ic[3] / 2) - (ci[1] + ci[3] / 2)
            off = math.hypot(dx, dy)
            ratio = max(ic[2], ic[3]) / max(ci[2], 1e-6)
            if off > 0.03:
                rep.add("ERROR", "icons", f"'{g}' icon is off-centre in its circle by {off:.2f} in", idx)
            if not 0.40 <= ratio <= 0.70:
                rep.add("ERROR", "icons", f"'{g}' icon is {ratio:.0%} of its circle (expected 40-70%)", idx)
        if ic and cd and (ic[0] < cd[0] - 0.02 or ic[1] < cd[1] - 0.02 or ic[0] + ic[2] > cd[0] + cd[2] + 0.02 or ic[1] + ic[3] > cd[1] + cd[3] + 0.02):
            rep.add("ERROR", "icons", f"'{g}' icon sticks out of its card", idx)
    pics = [(n, b) for (n, b, _h, _f, e, _t) in boxes if b and e.tag == P + "pic" and n != "bg-image"]
    for (pn, pb) in pics:
        for (tn, tb_, tt) in tb:
            ox = min(pb[0] + pb[2], tb_[0] + tb_[2]) - max(pb[0], tb_[0])
            oy = min(pb[1] + pb[3], tb_[1] + tb_[3]) - max(pb[1], tb_[1])
            if ox > 0.03 and oy > 0.03 and ox * oy > 0.05 * tb_[2] * tb_[3]:
                rep.add("ERROR", "icons", f"picture '{pn}' overlaps text box '{tn}'", idx)
    # RTL
    if rtl_deck:
        for p_ in root.iter(A + "p"):
            s = "".join(t.text or "" for t in p_.iter(A + "t"))
            if re.search(r"[\u0600-\u06ff]", s):
                ppr = p_.find(A + "pPr")
                if ppr is None or ppr.get("rtl") != "1":
                    rep.add("ERROR", "rtl", f"Arabic paragraph without rtl=1: {s[:40]!r}", idx)
                    break
    # transitions
    for child in root:
        node = None
        if child.tag == P + "transition":
            node = child
        elif child.tag == MC + "AlternateContent" and child.find(".//" + P + "transition") is not None:
            if child.find(MC + "Choice") is None or child.find(MC + "Fallback") is None:
                rep.add("ERROR", "motion", "AlternateContent transition needs both Choice and Fallback", idx)
            node = child.find(MC + "Fallback/" + P + "transition")
            ch = child.find(MC + "Choice/" + P + "transition")
            if ch is not None:
                d = ch.get("{%s}dur" % NS["p14"])
                if d is not None and not d.isdigit():
                    rep.add("ERROR", "motion", f"p14:dur must be integer milliseconds, got {d!r}", idx)
                kid = [etree.QName(k) for k in ch]
                for k in kid:
                    if k.namespace == NS["p14"] and k.localname not in KNOWN_P14:
                        rep.add("ERROR", "motion", f"unknown p14 transition '{k.localname}'", idx)
        if node is not None:
            for k in node:
                q = etree.QName(k)
                if q.namespace == NS["p"] and q.localname not in KNOWN_TR:
                    rep.add("ERROR", "motion", f"unknown transition '{q.localname}'", idx)
    # animations
    timing = root.find(P + "timing")
    if timing is not None:
        shape_ids = {nv.get("id") for nv in root.iter(P + "cNvPr")}
        seen = set()
        for c in timing.iter(P + "cTn"):
            cid = c.get("id")
            if cid in seen:
                rep.add("ERROR", "motion", f"duplicate animation node id {cid}", idx)
            seen.add(cid)
            if c.get("presetClass") and c.get("presetClass") not in ("entr", "exit", "emph", "path", "verb", "mediacall"):
                rep.add("ERROR", "motion", f"bad presetClass {c.get('presetClass')}", idx)
        for t in timing.iter(P + "spTgt"):
            if t.get("spid") not in shape_ids:
                rep.add("ERROR", "motion", f"animation targets missing shape id {t.get('spid')}", idx)
        for b in timing.iter(P + "bldP", P + "bldGraphic"):
            if b.get("spid") not in shape_ids:
                rep.add("ERROR", "motion", f"build list references missing shape id {b.get('spid')}", idx)
        if timing.find(".//" + P + "cTn[@nodeType='mainSeq']") is None:
            rep.add("ERROR", "motion", "timing has no mainSeq", idx)
    return [t for (_n, _b, _h, _f, _e, t) in boxes if t]


def deck_text(z):
    texts = []
    for part in slide_order(z):
        root = etree.fromstring(z.read(part))
        texts.append([ "".join(t.text or "" for t in p.iter(A + "t")).strip() for p in root.iter(A + "p")])
    return texts


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx")
    ap.add_argument("--spec")
    ap.add_argument("--preserve-from")
    ap.add_argument("--rtl", action="store_true")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--no-schema", action="store_true")
    ap.add_argument("--strict", action="store_true")
    a = ap.parse_args()
    if not Path(a.pptx).exists():
        print(f"ERROR: {a.pptx} not found", file=sys.stderr)
        return 2
    rep = Report(a.strict)
    try:
        z = zipfile.ZipFile(a.pptx)
    except zipfile.BadZipFile:
        print("ERROR: not a zip/pptx file", file=sys.stderr)
        return 2
    with z:
        check_package(z, a.pptx, rep)
        if rep.count("ERROR"):
            pass
        pres = etree.fromstring(z.read("ppt/presentation.xml"))
        sz = pres.find(P + "sldSz")
        sw, sh = int(sz.get("cx")) / EMU, int(sz.get("cy")) / EMU
        spec = json.loads(Path(a.spec).read_text(encoding="utf-8")) if a.spec else None
        rtl = a.rtl or pres.get("rtl") == "1" or bool(spec and spec.get("meta", {}).get("language") == "ar")
        parts = slide_order(z)
        for i, part in enumerate(parts, 1):
            check_slide(z, i, part, sw, sh, rep, rtl)
        texts = deck_text(z)
        flat = "\n".join("\n".join(t) for t in texts)
        for m in re.finditer(r"\b(lorem ipsum|TODO|TBD|\[insert|xxx+)\b", flat, re.I):
            rep.add("WARN", "content", f"leftover placeholder text: {m.group(0)!r}")
        for m in re.finditer(r"https?://\S+", flat):
            u = m.group(0).rstrip(".,);]")
            if not re.match(r"^https?://[A-Za-z0-9.-]+\.[A-Za-z]{2,}(/\S*)?$", u):
                rep.add("WARN", "content", f"malformed URL: {u}")
        if spec:
            n_spec = len(spec.get("slides", []))
            if n_spec != len(parts):
                rep.add("ERROR", "content", f"spec has {n_spec} slides but deck has {len(parts)}")
            for i, s in enumerate(spec.get("slides", []), 1):
                t = s.get("title")
                if t and i <= len(texts) and t.strip() not in texts[i - 1]:
                    rep.add("ERROR", "content", f"title not found on slide: {t[:50]!r}", i)
        if a.preserve_from:
            with zipfile.ZipFile(a.preserve_from) as zo:
                orig = [p for sl in deck_text(zo) for p in sl if p]
            norm = lambda s: re.sub(r"\s+", " ", s).strip()  # noqa: E731
            have = norm(flat)
            missing = [p for p in orig if norm(p) not in have]
            for p in missing[:15]:
                rep.add("ERROR", "content", f"original text missing after redesign: {p[:60]!r}")
            if not missing:
                rep.add("INFO", "content", f"all {len(orig)} original paragraphs preserved verbatim")
    if not a.no_schema:
        run_schema(a.pptx, rep)

    errors, warns = rep.count("ERROR"), rep.count("WARN")
    if a.json:
        print(json.dumps({"errors": errors, "warnings": warns, "items": rep.items}, indent=2, ensure_ascii=False))
    else:
        for it in rep.items:
            where = f" [slide {it['slide']}]" if it["slide"] else ""
            print(f"{it['level']:5s} {it['area']:8s}{where} {it['msg']}")
        print(f"summary: {len(parts)} slides, {errors} error(s), {warns} warning(s)")
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
