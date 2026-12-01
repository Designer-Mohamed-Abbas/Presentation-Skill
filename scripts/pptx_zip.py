"""Shared helpers: read/write PPTX packages while leaving untouched parts byte-identical.

Only the parts a script changes are re-serialised; every other zip entry is copied
verbatim, which is what lets "modify one slide" leave all other slides untouched.
"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path

try:
    from lxml import etree
except ImportError:  # pragma: no cover
    sys.exit("Missing dependency: lxml  ->  pip install lxml")

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main",
}
P = "{%s}" % NS["p"]
A = "{%s}" % NS["a"]
R = "{%s}" % NS["r"]
MC = "{%s}" % NS["mc"]


def slide_order(z: zipfile.ZipFile) -> list[str]:
    """Slide part names in presentation order (follows sldIdLst, not file names)."""
    pres = etree.fromstring(z.read("ppt/presentation.xml"))
    rels = etree.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
    rid_to_target = {r.get("Id"): r.get("Target") for r in rels}
    out = []
    for sld in pres.iter(P + "sldId"):
        tgt = rid_to_target.get(sld.get(R + "id"))
        if tgt:
            tgt = tgt.lstrip("/")
            out.append(tgt if tgt.startswith("ppt/") else "ppt/" + tgt)
    return out


def parse_slide_range(expr: str | None, count: int) -> list[int]:
    """'2-5,7' -> [2,3,4,5,7] (1-based, clipped to count). None -> all."""
    if not expr:
        return list(range(1, count + 1))
    keep: list[int] = []
    for part in expr.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            keep.extend(range(int(a), int(b) + 1))
        else:
            keep.append(int(part))
    return [n for n in keep if 1 <= n <= count]


def rewrite_package(src, dst, replacements: dict, removals: set | None = None) -> None:
    """Copy src->dst, swapping the given parts. All other entries are copied unchanged."""
    removals = removals or set()
    src, dst = Path(src), Path(dst)
    tmp = dst.with_name(dst.name + ".tmp")
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        names = set(zin.namelist())
        for item in zin.infolist():
            if item.filename in removals or item.filename.endswith("/"):
                continue  # folder entries are dropped: they can break cloud opening/co-editing
            data = replacements.get(item.filename)
            if data is None:
                data = zin.read(item.filename)
            zi = zipfile.ZipInfo(item.filename, date_time=item.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = item.external_attr
            zout.writestr(zi, data)
        for name, data in replacements.items():
            if name not in names:
                zout.writestr(name, data)
    tmp.replace(dst)


def serialize(root) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def shape_index(slide_root) -> dict:
    """Map shape name -> list of {id, tag, el} for every shape-like element on a slide."""
    out: dict = {}
    for el in slide_root.iter(P + "sp", P + "pic", P + "graphicFrame", P + "grpSp", P + "cxnSp"):
        nv = el.find(".//" + P + "cNvPr")
        if nv is None:
            continue
        out.setdefault(nv.get("name", ""), []).append(
            {"id": int(nv.get("id")), "tag": etree.QName(el).localname, "el": el}
        )
    return out
