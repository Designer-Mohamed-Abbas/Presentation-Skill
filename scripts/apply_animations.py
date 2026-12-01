#!/usr/bin/env python3
"""Apply native PowerPoint object animations to a .pptx (writes real <p:timing> XML).

Usage
  apply_animations.py IN.pptx OUT.pptx --auto [--slides 2-9] [--trigger afterPrevious|onClick]
  apply_animations.py IN.pptx OUT.pptx --spec deck.json      # explicit per-slide animations
  apply_animations.py IN.pptx OUT.pptx --slide 3 --target "reveal-2*" --effect zoom \
                      [--trigger onClick] [--duration 0.5] [--delay 0] [--direction left]
  apply_animations.py IN.pptx OUT.pptx --clear [--slides 4]
  apply_animations.py IN.pptx --list
  apply_animations.py --catalog

Effects
  entrance : appear fade fly float wipe zoom
  emphasis : pulse spin
  exit     : exit-fade exit-fly
  path     : path   (needs dx, dy: fractions of slide width/height, e.g. 0.2, 0)
Triggers : onClick | withPrevious | afterPrevious
Direction: side an object enters/leaves from: left | right | top | bottom (fly, wipe, exit-fly)

Auto mode ("motion language"): shapes are grouped by the objectName convention written by
create_presentation.js:  hero-N  -> title-slide reveal (fade, one after another)
                         reveal-N[:role] -> one reveal group per N (members enter together)
Roles override the effect: stat->zoom, chart->wipe, line->wipe, others -> fade.
Titles are not animated (the slide transition carries them). Max 8 groups per slide.
In RTL decks, wipe/fly enter from the right.
"""
from __future__ import annotations

import argparse
import fnmatch
import json
import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_zip import MC, NS, P, etree, parse_slide_range, rewrite_package, serialize, shape_index, slide_order  # noqa: E402

PNS = NS["p"]
ENTRANCE = {"appear", "fade", "fly", "float", "wipe", "zoom"}
EMPHASIS = {"pulse", "spin"}
EXIT = {"exit-fade", "exit-fly"}
ALL_EFFECTS = sorted(ENTRANCE | EMPHASIS | EXIT | {"path"})
DIRS = {"left": 8, "right": 2, "top": 1, "bottom": 4}
DIR_ALIASES = {"l": "left", "r": "right", "t": "top", "b": "bottom", "up": "top", "down": "bottom"}
WIPE_FILTER = {"left": "wipe(left)", "right": "wipe(right)", "top": "wipe(up)", "bottom": "wipe(down)"}
ROLE_EFFECT = {"stat": "zoom", "chart": "wipe", "line": "wipe"}
MAX_GROUPS = 8

# preset (id, class) -> label, for --list
PRESET_NAMES = {(1, "entr"): "appear", (10, "entr"): "fade", (2, "entr"): "fly", (42, "entr"): "float",
                (22, "entr"): "wipe", (53, "entr"): "zoom", (6, "emph"): "pulse", (8, "emph"): "spin",
                (10, "exit"): "exit-fade", (2, "exit"): "exit-fly", (0, "path"): "path"}


class AnimError(ValueError):
    pass


# ----------------------------------------------------------------------------- XML building
class Ids:
    def __init__(self, start=3):
        self.n = start - 1

    def __call__(self):
        self.n += 1
        return self.n


def _tgt(spid):
    return f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'


def _set_visibility(ids, spid, value="visible", delay=0):
    return (f'<p:set><p:cBhvr><p:cTn id="{ids()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="{delay}"/>'
            f'</p:stCondLst></p:cTn>{_tgt(spid)}<p:attrNameLst><p:attrName>style.visibility</p:attrName>'
            f'</p:attrNameLst></p:cBhvr><p:to><p:strVal val="{value}"/></p:to></p:set>')


def _anim_effect(ids, spid, filt, ms, transition="in"):
    return (f'<p:animEffect transition="{transition}" filter="{filt}"><p:cBhvr><p:cTn id="{ids()}" dur="{ms}"/>'
            f'{_tgt(spid)}</p:cBhvr></p:animEffect>')


def _anim_num(ids, spid, attr, v0, v1, ms, additive=False):
    add = ' additive="base"' if additive else ""
    return (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr{add}><p:cTn id="{ids()}" dur="{ms}" fill="hold"/>'
            f'{_tgt(spid)}<p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>'
            f'<p:tav tm="0"><p:val><p:strVal val="{v0}"/></p:val></p:tav>'
            f'<p:tav tm="100000"><p:val><p:strVal val="{v1}"/></p:val></p:tav></p:tavLst></p:anim>')


def _fly_values(direction, leaving=False):
    far = {"left": ("ppt_x", "0-#ppt_w/2"), "right": ("ppt_x", "1+#ppt_w/2"),
           "top": ("ppt_y", "0-#ppt_h/2"), "bottom": ("ppt_y", "1+#ppt_h/2")}[direction]
    attr, off = far
    home = f"#{attr}"
    return attr, (home, off) if leaving else (off, home)


def effect_children(ids, e: dict, spid: int):
    """-> (presetID, presetClass, presetSubtype, extra cTn attrs, children xml)"""
    name, ms = e["effect"], int(round(e["duration"] * 1000))
    d = e.get("direction")
    if name == "appear":
        return 1, "entr", 0, "", _set_visibility(ids, spid)
    if name == "fade":
        return 10, "entr", 0, "", _set_visibility(ids, spid) + _anim_effect(ids, spid, "fade", ms)
    if name == "fly":
        d = d or "bottom"
        attr, (v0, v1) = _fly_values(d)
        xs = (v0, v1) if attr == "ppt_x" else ("#ppt_x", "#ppt_x")
        ys = (v0, v1) if attr == "ppt_y" else ("#ppt_y", "#ppt_y")
        xml = (_set_visibility(ids, spid) + _anim_num(ids, spid, "ppt_x", *xs, ms, True)
               + _anim_num(ids, spid, "ppt_y", *ys, ms, True))
        return 2, "entr", DIRS[d], "", xml
    if name == "float":
        xml = (_set_visibility(ids, spid) + _anim_num(ids, spid, "ppt_y", "#ppt_y+.1", "#ppt_y", ms, True)
               + _anim_effect(ids, spid, "fade", ms))
        return 42, "entr", 0, "", xml
    if name == "wipe":
        d = d or "left"
        return 22, "entr", DIRS[d], "", _set_visibility(ids, spid) + _anim_effect(ids, spid, WIPE_FILTER[d], ms)
    if name == "zoom":
        xml = (_set_visibility(ids, spid) + _anim_num(ids, spid, "ppt_w", "0", "#ppt_w", ms)
               + _anim_num(ids, spid, "ppt_h", "0", "#ppt_h", ms) + _anim_effect(ids, spid, "fade", ms))
        return 53, "entr", 16, "", xml
    if name == "pulse":
        scale = int(float(e.get("scale", 1.12)) * 100000)
        xml = (f'<p:animScale><p:cBhvr><p:cTn id="{ids()}" dur="{ms}" autoRev="1" fill="hold"/>{_tgt(spid)}'
               f'</p:cBhvr><p:by x="{scale}" y="{scale}"/></p:animScale>')
        return 6, "emph", 0, "", xml
    if name == "spin":
        xml = (f'<p:animRot by="21600000"><p:cBhvr><p:cTn id="{ids()}" dur="{ms}" fill="hold"/>{_tgt(spid)}'
               f'<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>')
        return 8, "emph", 0, "", xml
    if name == "exit-fade":
        xml = _anim_effect(ids, spid, "fade", ms, "out") + _set_visibility(ids, spid, "hidden", max(ms - 1, 0))
        return 10, "exit", 0, "", xml
    if name == "exit-fly":
        d = d or "bottom"
        attr, (v0, v1) = _fly_values(d, leaving=True)
        xml = (_anim_num(ids, spid, "ppt_x", *((v0, v1) if attr == "ppt_x" else ("#ppt_x", "#ppt_x")), ms, True)
               + _anim_num(ids, spid, "ppt_y", *((v0, v1) if attr == "ppt_y" else ("#ppt_y", "#ppt_y")), ms, True)
               + _set_visibility(ids, spid, "hidden", max(ms - 1, 0)))
        return 2, "exit", DIRS[d], "", xml
    if name == "path":
        dx, dy = float(e.get("dx", 0.2)), float(e.get("dy", 0))
        xml = (f'<p:animMotion origin="layout" path="M 0 0 L {dx:g} {dy:g} E" pathEditMode="relative" ptsTypes="AA">'
               f'<p:cBhvr><p:cTn id="{ids()}" dur="{ms}" fill="hold"/>{_tgt(spid)}<p:attrNameLst>'
               f'<p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr>'
               f'<p:rCtr x="{dx / 2:g}" y="{dy / 2:g}"/></p:animMotion>')
        return 0, "path", 0, ' accel="50000" decel="50000"', xml
    raise AnimError(f"unknown effect '{name}'. Supported: {', '.join(ALL_EFFECTS)}")


def build_timing(effects: list[dict], shapes: dict[int, dict]):
    """effects: ordered list of normalised dicts {spid, effect, trigger, duration, delay, ...}.

    Nesting follows PowerPoint: one outer <p:par> per click (or one auto-start group), a middle
    <p:par> per 'after previous' block, and effect <p:par>s (clickEffect/withEffect/afterEffect).
    """
    ids = Ids(3)
    # group into clicks -> blocks -> effects
    clicks: list[dict] = []
    for e in effects:
        trig = e["trigger"]
        if trig == "onClick" or not clicks:
            clicks.append({"auto": trig != "onClick", "blocks": []})
        click = clicks[-1]
        if trig == "afterPrevious" or not click["blocks"]:
            click["blocks"].append([])
        click["blocks"][-1].append(e)

    out = []
    for click in clicks:
        outer_id = ids()
        cond = '<p:cond delay="indefinite"/>'
        if click["auto"]:
            cond += '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>'
        blocks_xml = []
        cursor = 0
        for bi, block in enumerate(click["blocks"]):
            mid_id = ids()
            effs_xml = []
            block_end = 0
            for ei, e in enumerate(block):
                spid = e["spid"]
                if ei == 0:
                    node_type = "clickEffect" if (bi == 0 and not click["auto"]) else "afterEffect"
                else:
                    node_type = "withEffect"
                eff_id = ids()
                delay_ms = int(round(e["delay"] * 1000))
                preset, pclass, sub, extra, children = effect_children(ids, e, spid)
                grp = ' grpId="0"' if shapes[spid]["tag"] in ("sp", "graphicFrame") else ""
                effs_xml.append(
                    f'<p:par><p:cTn id="{eff_id}" presetID="{preset}" presetClass="{pclass}" presetSubtype="{sub}"'
                    f' fill="hold"{grp}{extra} nodeType="{node_type}"><p:stCondLst><p:cond delay="{delay_ms}"/>'
                    f'</p:stCondLst><p:childTnLst>{children}</p:childTnLst></p:cTn></p:par>')
                block_end = max(block_end, delay_ms + int(round(e["duration"] * 1000)))
            blocks_xml.append(
                f'<p:par><p:cTn id="{mid_id}" fill="hold"><p:stCondLst><p:cond delay="{cursor}"/></p:stCondLst>'
                f'<p:childTnLst>{"".join(effs_xml)}</p:childTnLst></p:cTn></p:par>')
            cursor += block_end
        out.append(f'<p:par><p:cTn id="{outer_id}" fill="hold"><p:stCondLst>{cond}</p:stCondLst><p:childTnLst>'
                   f'{"".join(blocks_xml)}</p:childTnLst></p:cTn></p:par>')

    bld = []
    seen = set()
    for e in effects:
        spid = e["spid"]
        if spid in seen:
            continue
        seen.add(spid)
        info = shapes[spid]
        if info["tag"] == "graphicFrame":
            bld.append(f'<p:bldGraphic spid="{spid}" grpId="0"><p:bldAsOne/></p:bldGraphic>')
        elif info["tag"] == "sp" and info["el"].find(P + "txBody") is not None:
            has_fill = info["el"].find(P + "spPr/{%s}solidFill" % NS["a"]) is not None
            bld.append(f'<p:bldP spid="{spid}" grpId="0"{" animBg=" + chr(34) + "1" + chr(34) if has_fill else ""}/>')
    xml = (f'<p:timing xmlns:p="{PNS}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" '
           f'nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" '
           f'nodeType="mainSeq"><p:childTnLst>{"".join(out)}</p:childTnLst></p:cTn><p:prevCondLst>'
           f'<p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst>'
           f'<p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
           f'</p:childTnLst></p:cTn></p:par></p:tnLst>'
           f'{"<p:bldLst>" + "".join(bld) + "</p:bldLst>" if bld else ""}</p:timing>')
    return etree.fromstring(xml)


# ----------------------------------------------------------------------------- planning
def norm_effect(e: dict, defaults: dict) -> dict:
    eff = dict(defaults)
    eff.update({k: v for k, v in e.items() if v is not None})
    eff["effect"] = eff.get("effect", "fade")
    if eff["effect"] not in ALL_EFFECTS:
        raise AnimError(f"unknown effect '{eff['effect']}'. Supported: {', '.join(ALL_EFFECTS)}")
    if eff.get("trigger", "afterPrevious") not in ("onClick", "withPrevious", "afterPrevious"):
        raise AnimError(f"unknown trigger '{eff.get('trigger')}'")
    d = eff.get("direction")
    if d:
        d = DIR_ALIASES.get(d, d)
        if d not in DIRS:
            raise AnimError(f"direction must be one of {sorted(DIRS)}; got '{d}'")
        eff["direction"] = d
    eff.setdefault("trigger", "afterPrevious")
    eff["duration"] = float(eff.get("duration", 0.5))
    eff["delay"] = float(eff.get("delay", 0))
    return eff


def plan_auto(index: dict, *, trigger="afterPrevious", rtl=False, duration=0.5, stagger=0.1):
    """Group reveal-N / hero-N shapes into ordered effects."""
    pat = re.compile(r"^(hero|reveal)-(\d+)(?::(\w+))?$")
    groups: dict[tuple, list] = {}
    for name, items in index.items():
        m = pat.match(name)
        if not m:
            continue
        kind, n, role = m.group(1), int(m.group(2)), m.group(3)
        groups.setdefault((0 if kind == "hero" else 1, n), []).append((name, role, items[0]))
    plan, notes = [], []
    keys = sorted(groups)
    if len(keys) > MAX_GROUPS:
        notes.append(f"{len(keys)} reveal groups; animating the first {MAX_GROUPS} only")
        keys = keys[:MAX_GROUPS]
    enter_from = "right" if rtl else "left"
    for gi, key in enumerate(keys):
        members = sorted(groups[key], key=lambda t: t[2]["id"])
        for mi, (name, role, info) in enumerate(members):
            eff = ROLE_EFFECT.get(role or "", "fade")
            e = {"spid": info["id"], "effect": eff, "duration": duration + (0.2 if eff in ("zoom", "wipe") else 0)}
            if eff == "wipe":
                e["direction"] = enter_from
            if mi == 0:
                e["trigger"] = "onClick" if (trigger == "onClick" and key[0] == 1) else "afterPrevious"
                e["delay"] = stagger if gi > 0 else 0
            else:
                e["trigger"] = "withPrevious"
                e["delay"] = 0
            plan.append(norm_effect(e, {}))
    return plan, notes


def plan_explicit(index: dict, entries: list[dict], defaults: dict):
    plan = []
    for entry in entries:
        pattern = entry.get("target")
        if not pattern:
            raise AnimError("animation entry needs 'target' (shape name or glob)")
        matches = [(n, v[0]) for n, v in index.items() if fnmatch.fnmatchcase(n, pattern)]
        if not matches:
            raise AnimError(f"target '{pattern}' matches no shape (available: {', '.join(sorted(index))[:300]})")
        matches.sort(key=lambda t: t[1]["id"])
        for i, (_n, info) in enumerate(matches):
            e = norm_effect({k: v for k, v in entry.items() if k != "target"}, defaults)
            e["spid"] = info["id"]
            if i > 0:
                e["trigger"], e["delay"] = "withPrevious", 0.0
            plan.append(e)
    return plan


def is_rtl(z: zipfile.ZipFile) -> bool:
    try:
        root = etree.fromstring(z.read("ppt/presentation.xml"))
        return root.get("rtl") == "1"
    except Exception:
        return False


def set_timing(root, timing_el) -> None:
    for old in root.findall(P + "timing"):
        root.remove(old)
    if timing_el is None:
        return
    anchor = None
    for child in root:
        local = etree.QName(child).localname
        if local in ("cSld", "clrMapOvr", "transition") or (
                child.tag == MC + "AlternateContent" and child.find(".//" + P + "transition") is not None):
            anchor = child
    anchor.addnext(timing_el)


def describe_timing(root, index_by_id) -> list[str]:
    timing = root.find(P + "timing")
    if timing is None:
        return []
    lines = []
    for c in timing.iter(P + "cTn"):
        if c.get("presetID") is None:
            continue
        tgt = c.find(".//" + P + "spTgt")
        spid = int(tgt.get("spid")) if tgt is not None else None
        label = PRESET_NAMES.get((int(c.get("presetID")), c.get("presetClass")), f"preset{c.get('presetID')}")
        delay = c.find(P + "stCondLst/" + P + "cond").get("delay")
        lines.append(f"{label} -> {index_by_id.get(spid, spid)} [{c.get('nodeType')}, delay={delay}ms]")
    return lines


def process(src, dst, *, mode, slides=None, spec=None, trigger="afterPrevious", cli_entry=None,
            duration=0.5, clear=False):
    log: list[str] = []
    with zipfile.ZipFile(src) as z:
        parts = slide_order(z)
        targets = set(parse_slide_range(slides, len(parts)))
        rtl = bool(spec and spec.get("meta", {}).get("language") == "ar") or is_rtl(z)
        repl = {}
        for i, part in enumerate(parts, start=1):
            if i not in targets:
                continue
            root = etree.fromstring(z.read(part))
            index = shape_index(root)
            by_id = {v[0]["id"]: k for k, v in index.items()}
            shapes = {v[0]["id"]: v[0] for v in index.values()}
            plan, notes = None, []
            if clear:
                set_timing(root, None)
                repl[part] = serialize(root)
                log.append(f"slide {i}: animations cleared")
                continue
            if mode == "spec":
                s = spec["slides"][i - 1] if i - 1 < len(spec["slides"]) else {}
                motion = spec.get("motion", {})
                defaults = motion.get("animation_defaults", {})
                if s.get("animations") == "none" or s.get("animate") is False or motion.get("animations") == "none":
                    plan = []
                elif isinstance(s.get("animations"), list):
                    plan = plan_explicit(index, s["animations"], defaults)
                else:
                    plan, notes = plan_auto(index, trigger=motion.get("trigger", trigger), rtl=rtl,
                                            duration=float(motion.get("duration", duration)))
            elif mode == "auto":
                plan, notes = plan_auto(index, trigger=trigger, rtl=rtl, duration=duration)
            else:  # single CLI entry
                plan = plan_explicit(index, [cli_entry], {})
            if plan:
                set_timing(root, build_timing(plan, shapes))
            else:
                set_timing(root, None)
            repl[part] = serialize(root)
            msg = f"slide {i}: {len(plan)} effect(s)" if plan else f"slide {i}: no animation"
            for n in notes:
                msg += f"  [note: {n}]"
            log.append(msg)
            for line in describe_timing(root, by_id):
                log.append("    " + line)
    rewrite_package(src, dst, repl)
    return log


def list_deck(src) -> list[str]:
    out = []
    with zipfile.ZipFile(src) as z:
        for i, part in enumerate(slide_order(z), 1):
            root = etree.fromstring(z.read(part))
            index = shape_index(root)
            by_id = {v[0]["id"]: k for k, v in index.items()}
            lines = describe_timing(root, by_id)
            out.append(f"slide {i}: {len(lines)} effect(s)" if lines else f"slide {i}: none")
            out.extend("    " + ln for ln in lines)
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input", nargs="?")
    ap.add_argument("output", nargs="?")
    ap.add_argument("--auto", action="store_true")
    ap.add_argument("--spec")
    ap.add_argument("--slide", type=int, help="single slide for --target mode")
    ap.add_argument("--slides", help="range such as 2-5,8")
    ap.add_argument("--target")
    ap.add_argument("--effect")
    ap.add_argument("--trigger", default=None)
    ap.add_argument("--duration", type=float, default=0.5)
    ap.add_argument("--delay", type=float, default=0.0)
    ap.add_argument("--direction")
    ap.add_argument("--dx", type=float)
    ap.add_argument("--dy", type=float)
    ap.add_argument("--clear", action="store_true")
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--catalog", action="store_true")
    a = ap.parse_args()
    if a.catalog:
        print("entrance:", ", ".join(sorted(ENTRANCE)))
        print("emphasis:", ", ".join(sorted(EMPHASIS)))
        print("exit    :", ", ".join(sorted(EXIT)))
        print("path    : path (dx, dy)")
        return 0
    if not a.input or not Path(a.input).exists():
        ap.error("input .pptx required and must exist")
    try:
        if a.list:
            print("\n".join(list_deck(a.input)))
            return 0
        if not a.output:
            ap.error("output path required")
        slides = str(a.slide) if a.slide else a.slides
        if a.clear:
            log = process(a.input, a.output, mode="clear", slides=slides, clear=True)
        elif a.spec:
            spec = json.loads(Path(a.spec).read_text(encoding="utf-8"))
            log = process(a.input, a.output, mode="spec", spec=spec, slides=slides,
                          trigger=a.trigger or "afterPrevious", duration=a.duration)
        elif a.auto:
            log = process(a.input, a.output, mode="auto", slides=slides, trigger=a.trigger or "afterPrevious",
                          duration=a.duration)
        elif a.target and a.effect:
            entry = {"target": a.target, "effect": a.effect, "trigger": a.trigger or "afterPrevious",
                     "duration": a.duration, "delay": a.delay, "direction": a.direction, "dx": a.dx, "dy": a.dy}
            log = process(a.input, a.output, mode="cli", slides=slides, cli_entry=entry)
        else:
            ap.error("choose --auto, --spec, --target/--effect, --clear or --list")
    except (AnimError, zipfile.BadZipFile, KeyError, json.JSONDecodeError) as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 2
    print("\n".join(log))
    return 0


if __name__ == "__main__":
    sys.exit(main())
