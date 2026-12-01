#!/usr/bin/env python3
"""Apply native PowerPoint slide transitions to a .pptx (writes real <p:transition> XML).

Usage
  apply_transitions.py IN.pptx OUT.pptx --type fade [--duration 0.7] [--direction l]
                       [--slides 2-5] [--advance-after 8] [--through-black]
  apply_transitions.py IN.pptx OUT.pptx --spec deck.json     # per-slide / per-layout rules
  apply_transitions.py IN.pptx OUT.pptx --remove [--slides 3]
  apply_transitions.py IN.pptx --list                        # show what each slide has
  apply_transitions.py --catalog                             # supported transition names

Spec rules (deck.json): motion.transition (default for every slide),
motion.by_layout.{layout}, slides[i].transition. Each is "fade" | "none" |
{"type": "push", "duration": 0.7, "direction": "l", "advance_after": 5}.
Precedence: slide > by_layout > default. Slide 1 uses motion.first_slide_transition if set.

Compatibility
  * Classic transitions (fade, push, wipe, split, cover, pull, ...) are plain <p:transition>.
  * PowerPoint 2010+ transitions (reveal, vortex, ripple, ...) and a custom duration are written
    inside <mc:AlternateContent> with a plain-fade fallback so older readers still open the file.
  * morph (PowerPoint 2019/365) is written the same way with a fade fallback. It only *morphs*
    when adjacent slides share identically-named objects (create_presentation.js names them).
"""
from __future__ import annotations

import argparse
import copy
import json
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_zip import MC, NS, P, etree, parse_slide_range, rewrite_package, serialize, slide_order  # noqa: E402

# name -> (namespace prefix, element, allowed attr->values (first = default direction))
CLASSIC = {
    "fade": ("p", "fade", {}),
    "push": ("p", "push", {"dir": ["l", "r", "u", "d"]}),
    "wipe": ("p", "wipe", {"dir": ["l", "r", "u", "d"]}),
    "cover": ("p", "cover", {"dir": ["l", "r", "u", "d", "lu", "ru", "ld", "rd"]}),
    "pull": ("p", "pull", {"dir": ["l", "r", "u", "d", "lu", "ru", "ld", "rd"]}),
    "split": ("p", "split", {"orient": ["horz", "vert"], "dir": ["out", "in"]}),
    "zoom": ("p", "zoom", {"dir": ["in", "out"]}),
    "blinds": ("p", "blinds", {"dir": ["horz", "vert"]}),
    "checker": ("p", "checker", {"dir": ["horz", "vert"]}),
    "comb": ("p", "comb", {"dir": ["horz", "vert"]}),
    "randomBar": ("p", "randomBar", {"dir": ["horz", "vert"]}),
    "strips": ("p", "strips", {"dir": ["ld", "lu", "rd", "ru"]}),
    "wheel": ("p", "wheel", {"spokes": ["1", "2", "3", "4", "8"]}),
    "circle": ("p", "circle", {}),
    "diamond": ("p", "diamond", {}),
    "plus": ("p", "plus", {}),
    "wedge": ("p", "wedge", {}),
    "dissolve": ("p", "dissolve", {}),
    "newsflash": ("p", "newsflash", {}),
    "cut": ("p", "cut", {}),
    "random": ("p", "random", {}),
}
P14_ONLY = {
    "reveal": ("p14", "reveal", {"dir": ["l", "r"]}),
    "vortex": ("p14", "vortex", {"dir": ["l", "r", "u", "d"]}),
    "ripple": ("p14", "ripple", {"dir": ["center", "lu", "ld", "ru", "rd"]}),
    "honeycomb": ("p14", "honeycomb", {}),
    "glitter": ("p14", "glitter", {"dir": ["l", "r", "u", "d"]}),
    "switch": ("p14", "switch", {"dir": ["l", "r"]}),
    "flip": ("p14", "flip", {"dir": ["l", "r"]}),
    "ferris": ("p14", "ferris", {"dir": ["l", "r"]}),
    "gallery": ("p14", "gallery", {"dir": ["l", "r"]}),
    "conveyor": ("p14", "conveyor", {"dir": ["l", "r"]}),
    "pan": ("p14", "pan", {"dir": ["l", "r", "u", "d"]}),
    "flash": ("p14", "flash", {}),
    "prism": ("p14", "prism", {"dir": ["l", "r", "u", "d"]}),
    "doors": ("p14", "doors", {"dir": ["horz", "vert"]}),
    "window": ("p14", "window", {"dir": ["horz", "vert"]}),
    "warp": ("p14", "warp", {"dir": ["in", "out"]}),
    "flythrough": ("p14", "flythrough", {"dir": ["in", "out"]}),
}
ALIASES = {"fade-through-black": "fade", "none": "none", "off": "none"}
ALL_NAMES = sorted(list(CLASSIC) + list(P14_ONLY) + ["morph", "none"])


class TransitionError(ValueError):
    pass


def normalise(spec) -> dict | None:
    """str | dict | None -> {'type','duration','direction','advance_after','through_black'} or None."""
    if spec in (None, False):
        return None
    if isinstance(spec, str):
        spec = {"type": spec}
    t = ALIASES.get(spec.get("type", "fade"), spec.get("type", "fade"))
    if t == "none":
        return {"type": "none"}
    if t not in CLASSIC and t not in P14_ONLY and t != "morph":
        raise TransitionError(f"unknown transition '{t}'. Supported: {', '.join(ALL_NAMES)}")
    return {
        "type": t,
        "duration": spec.get("duration"),
        "direction": spec.get("direction"),
        "advance_after": spec.get("advance_after"),
        "through_black": bool(spec.get("through_black", False)),
    }


def _speed(duration):
    if duration is None:
        return "med"
    return "fast" if duration < 0.5 else ("med" if duration <= 1.0 else "slow")


def build_transition(t: dict):
    """Return the element (a <p:transition> or an <mc:AlternateContent>) for a normalised spec."""
    name = t["type"]
    dur = t.get("duration")
    ms = int(round(dur * 1000)) if dur else None
    base_attrs = {"spd": _speed(dur)}
    if t.get("advance_after"):
        base_attrs["advTm"] = str(int(float(t["advance_after"]) * 1000))

    def plain_fade():
        tr = etree.Element("{%s}transition" % NS["p"], base_attrs)
        etree.SubElement(tr, "{%s}fade" % NS["p"])
        return tr

    if name == "morph":
        ac = etree.Element(MC + "AlternateContent", nsmap={"mc": NS["mc"], "p159": NS["p159"], "p14": NS["p14"]})
        ch = etree.SubElement(ac, MC + "Choice", {"Requires": "p159"})
        tr2 = etree.SubElement(ch, "{%s}transition" % NS["p"], base_attrs)
        tr2.set("{%s}dur" % NS["p14"], str(ms or 2000))
        etree.SubElement(tr2, "{%s}morph" % NS["p159"], {"option": "byObject"})
        fb = etree.SubElement(ac, MC + "Fallback")
        fb.append(plain_fade())
        return ac

    table = CLASSIC if name in CLASSIC else P14_ONLY
    prefix, tag, allowed = table[name]
    extra: dict = {}
    d = t.get("direction")
    if d:
        # a direction value may belong to any of the transition's attributes (split: orient horz/vert, dir in/out)
        hit = [attr for attr, values in allowed.items() if d in values]
        if not hit:
            raise TransitionError(f"direction '{d}' invalid for {name}; allowed: "
                                  + ", ".join(f"{k}={v}" for k, v in allowed.items()) if allowed else
                                  f"{name} takes no direction")
        extra[hit[0]] = d
    if name == "fade" and t.get("through_black"):
        extra["thruBlk"] = "1"

    if prefix == "p" and ms is None:
        tr = etree.Element("{%s}transition" % NS["p"], base_attrs)
        etree.SubElement(tr, "{%s}%s" % (NS["p"], tag), extra)
        return tr

    ac = etree.Element(MC + "AlternateContent", nsmap={"mc": NS["mc"], "p14": NS["p14"]})
    ch = etree.SubElement(ac, MC + "Choice", {"Requires": "p14"})
    tr = etree.SubElement(ch, "{%s}transition" % NS["p"], base_attrs)
    if ms:
        tr.set("{%s}dur" % NS["p14"], str(ms))
    etree.SubElement(tr, "{%s}%s" % (NS[prefix], tag), extra)
    fb = etree.SubElement(ac, MC + "Fallback")
    fb.append(plain_fade() if prefix == "p14" else _classic_fallback(tag, extra, base_attrs))
    return ac


def _classic_fallback(tag, extra, attrs):
    tr = etree.Element("{%s}transition" % NS["p"], attrs)
    etree.SubElement(tr, "{%s}%s" % (NS["p"], tag), extra)
    return tr


def _find_transition_nodes(root):
    """Existing transition elements: bare <p:transition> or an AlternateContent wrapping one."""
    nodes = []
    for child in root:
        if child.tag == P + "transition":
            nodes.append(child)
        elif child.tag == MC + "AlternateContent" and child.find(".//" + P + "transition") is not None:
            nodes.append(child)
    return nodes


def set_transition(root, t: dict | None) -> None:
    for n in _find_transition_nodes(root):
        root.remove(n)
    if t is None or t.get("type") == "none":
        return
    new = build_transition(t)
    # schema order: cSld, clrMapOvr, transition, timing, extLst
    anchor = root.find(P + "clrMapOvr")
    if anchor is None:
        anchor = root.find(P + "cSld")
    anchor.addnext(new)


def describe(root) -> str:
    nodes = _find_transition_nodes(root)
    if not nodes:
        return "none"
    node = nodes[0]
    tr = node if node.tag == P + "transition" else node.find(".//" + P + "transition")
    kids = [etree.QName(c).localname for c in tr]
    dur = tr.get("{%s}dur" % NS["p14"])
    extra = f" dur={dur}ms" if dur else ""
    adv = f" auto-advance={tr.get('advTm')}ms" if tr.get("advTm") else ""
    return f"{'/'.join(kids) or 'cut'}{extra}{adv}"


def resolve_for_spec(spec: dict, idx0: int):
    motion = spec.get("motion", {})
    slide = spec["slides"][idx0] if idx0 < len(spec.get("slides", [])) else {}
    if "transition" in slide:
        return normalise(slide["transition"])
    by_layout = motion.get("by_layout", {})
    if idx0 == 0 and "first_slide_transition" in motion:
        return normalise(motion["first_slide_transition"])
    if slide.get("layout") in by_layout:
        return normalise(by_layout[slide["layout"]])
    return normalise(motion.get("transition", "fade"))


def apply(src, dst, *, global_t=None, slides=None, spec=None, remove=False) -> list[str]:
    log: list[str] = []
    with zipfile.ZipFile(src) as z:
        parts = slide_order(z)
        targets = set(parse_slide_range(slides, len(parts)))
        repl = {}
        for i, part in enumerate(parts, start=1):
            if i not in targets:
                continue
            root = etree.fromstring(z.read(part))
            if remove:
                t = {"type": "none"}
            elif spec is not None:
                t = resolve_for_spec(spec, i - 1)
                if t is None:
                    continue
            else:
                t = global_t
            set_transition(root, t)
            repl[part] = serialize(root)
            log.append(f"slide {i}: {describe(root)}")
    rewrite_package(src, dst, repl)
    return log


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input", nargs="?")
    ap.add_argument("output", nargs="?")
    ap.add_argument("--type", help="transition name (see --catalog)")
    ap.add_argument("--duration", type=float)
    ap.add_argument("--direction")
    ap.add_argument("--advance-after", type=float, dest="advance_after")
    ap.add_argument("--through-black", action="store_true")
    ap.add_argument("--slides", help="e.g. 2-5,8 (default all)")
    ap.add_argument("--spec", help="deck spec JSON with motion rules")
    ap.add_argument("--remove", action="store_true")
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--catalog", action="store_true")
    a = ap.parse_args()

    if a.catalog:
        print("classic :", ", ".join(sorted(CLASSIC)))
        print("p14     :", ", ".join(sorted(P14_ONLY)), "(PowerPoint 2010+, fade fallback)")
        print("morph   : PowerPoint 2019/365 (fade fallback)")
        return 0
    if not a.input or not Path(a.input).exists():
        ap.error("input .pptx required and must exist")
    if a.list:
        with zipfile.ZipFile(a.input) as z:
            for i, part in enumerate(slide_order(z), 1):
                print(f"slide {i}: {describe(etree.fromstring(z.read(part)))}")
        return 0
    if not a.output:
        ap.error("output path required")
    try:
        if a.spec:
            spec = json.loads(Path(a.spec).read_text(encoding="utf-8"))
            log = apply(a.input, a.output, spec=spec, slides=a.slides)
        elif a.remove:
            log = apply(a.input, a.output, remove=True, slides=a.slides)
        else:
            if not a.type:
                ap.error("--type, --spec or --remove required")
            t = normalise({"type": a.type, "duration": a.duration, "direction": a.direction,
                           "advance_after": a.advance_after, "through_black": a.through_black})
            log = apply(a.input, a.output, global_t=t, slides=a.slides)
    except (TransitionError, zipfile.BadZipFile, KeyError) as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 2
    print("\n".join(log))
    return 0


if __name__ == "__main__":
    sys.exit(main())
