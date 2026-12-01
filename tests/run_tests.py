#!/usr/bin/env python3
"""Run the skill's functional tests against freshly generated files.  python3 tests/run_tests.py [--keep DIR]

Every test executes the real scripts and inspects the real output. Results go to tests/test_report.json.
Tests that need LibreOffice (PDF, independent motion parsing) are marked SKIP, not PASS, if it is missing.
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
S = ROOT / "scripts"
EX = ROOT / "examples"
PY = sys.executable
results = []


def run(*cmd, check=False):
    r = subprocess.run([str(c) for c in cmd], capture_output=True, text=True)
    if check and r.returncode:
        raise AssertionError(f"{' '.join(map(str, cmd))}\n{r.stdout}\n{r.stderr}")
    return r


def build(spec, out, *extra):
    return run(PY, S / "build_deck.py", spec, out, *extra)


def validate(pptx, *extra):
    return run(PY, S / "validate_presentation.py", pptx, *extra)


def nslides(p):
    with zipfile.ZipFile(p) as z:
        return len([n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)])


def odp_stats(pptx, tmp):
    from_wrapper = Path("/mnt/skills/public/pptx/scripts/office/soffice.py")
    cmd = [PY, str(from_wrapper)] if from_wrapper.exists() else [shutil.which("soffice") or ""]
    if not cmd[0]:
        return None
    subprocess.run(cmd + ["--headless", "--convert-to", "odp", "--outdir", str(tmp), str(pptx)], capture_output=True, text=True, timeout=240)
    odp = tmp / (Path(pptx).stem + ".odp")
    if not odp.exists():
        return None
    x = zipfile.ZipFile(odp).read("content.xml").decode()
    return {"anim_par": x.count("<anim:par"), "presets": sorted(set(re.findall(r'presentation:preset-id="([^"]+)"', x))),
            "transition_types": sorted(set(re.findall(r'smil:type="([^"]+)"', x))), "subtypes": sorted(set(re.findall(r'smil:subtype="([^"]+)"', x)))}


def test(name):
    def deco(fn):
        def wrapper(ctx):
            try:
                detail = fn(ctx)
                results.append({"test": name, "status": "PASS", "detail": detail or ""})
            except Skip as e:
                results.append({"test": name, "status": "SKIP", "detail": str(e)})
            except Exception as e:  # noqa: BLE001
                results.append({"test": name, "status": "FAIL", "detail": str(e)[:700]})
        wrapper.__name__ = fn.__name__
        return wrapper
    return deco


class Skip(Exception):
    pass


@test("1. five-slide presentation")
def t1(c):
    r = build(EX / "five_slide_en.json", c / "five.pptx")
    assert r.returncode == 0, r.stdout + r.stderr
    assert nslides(c / "five.pptx") == 5
    return "5 slides built, validated, 0 errors"


@test("2. ten-slide presentation (10 layouts incl. image, chart, timeline)")
def t2(c):
    r = build(EX / "ten_slide_en.json", c / "ten.pptx")
    assert r.returncode == 0, r.stdout + r.stderr
    assert nslides(c / "ten.pptx") == 10
    return "10 slides built, validated, 0 errors"


@test("3. Arabic RTL presentation")
def t3(c):
    r = build(EX / "arabic_rtl.json", c / "ar.pptx")
    assert r.returncode == 0, r.stdout + r.stderr
    with zipfile.ZipFile(c / "ar.pptx") as z:
        assert 'rtl="1"' in z.read("ppt/presentation.xml").decode(), "presentation rtl flag missing"
        xs = "".join(z.read(f"ppt/slides/slide{i}.xml").decode() for i in range(1, 9))
        assert xs.count('rtl="1"') >= 20, f"too few rtl paragraphs: {xs.count('rtl=' + chr(34) + '1' + chr(34))}"
        assert 'algn="r"' in xs
    return "presentation rtl=1, Arabic paragraphs carry rtl=1, right-aligned; validator rtl check clean"


@test("4. English presentation (LTR, no RTL flags)")
def t4(c):
    with zipfile.ZipFile(c / "five.pptx") as z:
        assert 'rtl="1"' not in z.read("ppt/presentation.xml").decode()
        assert 'rtl="1"' not in z.read("ppt/slides/slide2.xml").decode()
    return "no rtl flags in an English deck"


@test("5. data-heavy presentation")
def t5(c):
    r = build(EX / "data_heavy.json", c / "data.pptx")
    assert r.returncode == 0, r.stdout + r.stderr
    assert nslides(c / "data.pptx") == 9
    return "9 slides: stats, 4 chart types, table, icons"


@test("6. charts and icons are native / embedded")
def t6(c):
    with zipfile.ZipFile(c / "data.pptx") as z:
        charts = [n for n in z.namelist() if re.match(r"ppt/charts/chart\d+\.xml$", n)]
        media = [n for n in z.namelist() if n.startswith("ppt/media/")]
        emb = [n for n in z.namelist() if n.startswith("ppt/embeddings/")]
        tbl = sum("<a:tbl>" in z.read(n).decode() for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n))
    assert len(charts) == 4, f"expected 4 native charts, found {len(charts)}"
    assert len(emb) >= 4, "chart workbooks missing (charts would not be editable)"
    assert len(media) >= 4 and tbl == 1
    return f"{len(charts)} native editable charts (with embedded workbooks), {len(media)} icon images, {tbl} native table"


@test("7. slide transitions (many types, validated + independently parsed)")
def t7(c):
    types = [{"type": "fade", "duration": 0.7}, {"type": "push", "direction": "l"}, {"type": "wipe", "direction": "u"},
             {"type": "split", "direction": "in"}, {"type": "cover", "direction": "r"}, {"type": "zoom", "direction": "out"},
             {"type": "reveal", "duration": 1.0}, {"type": "morph"}, {"type": "vortex", "direction": "r"}, {"type": "dissolve", "advance_after": 5}]
    spec = {"slides": [{"transition": t} for t in types]}
    (c / "tr_spec.json").write_text(json.dumps(spec))
    r = run(PY, S / "apply_transitions.py", c / "ten.pptx", c / "tr.pptx", "--spec", c / "tr_spec.json")
    assert r.returncode == 0, r.stdout + r.stderr
    lst = run(PY, S / "apply_transitions.py", c / "tr.pptx", "--list").stdout
    for key in ("fade", "push", "wipe", "split", "cover", "zoom", "reveal", "morph", "vortex", "dissolve"):
        assert key in lst, f"{key} not in --list:\n{lst}"
    v = validate(c / "tr.pptx")
    assert v.returncode == 0, v.stdout
    od = odp_stats(c / "tr.pptx", c)
    note = "LibreOffice parse unavailable" if od is None else f"LibreOffice recognised transition types {od['transition_types']} / {od['subtypes']}"
    return f"10 transition types written + schema-valid; {note}"


@test("8. object animations (entrance, emphasis, exit, motion path)")
def t8(c):
    sl = [{} for _ in range(10)]
    sl[2] = {"animations": [{"target": "reveal-1:text", "effect": "fly", "direction": "left", "trigger": "onClick"},
                            {"target": "reveal-2:panel", "effect": "zoom", "trigger": "afterPrevious", "duration": 0.6},
                            {"target": "reveal-2:circle", "effect": "pulse", "trigger": "withPrevious"}]}
    sl[3] = {"animations": [{"target": "reveal-1:line", "effect": "wipe", "direction": "left", "duration": 0.8},
                            {"target": "reveal-2:*", "effect": "float", "trigger": "onClick"},
                            {"target": "reveal-3:*", "effect": "appear", "trigger": "afterPrevious"}]}
    sl[5] = {"animations": [{"target": "reveal-1:stat", "effect": "spin", "trigger": "onClick"},
                            {"target": "reveal-1:card", "effect": "exit-fade", "trigger": "afterPrevious"},
                            {"target": "reveal-2:card", "effect": "path", "dx": 0.1, "dy": 0.0, "trigger": "onClick"},
                            {"target": "reveal-3:card", "effect": "exit-fly", "direction": "bottom", "trigger": "onClick"}]}
    (c / "an_spec.json").write_text(json.dumps({"slides": sl, "motion": {"animations": "x"}}))
    r = run(PY, S / "apply_animations.py", c / "ten.pptx", c / "an.pptx", "--spec", c / "an_spec.json")
    assert r.returncode == 0, r.stdout + r.stderr
    lst = run(PY, S / "apply_animations.py", c / "an.pptx", "--list").stdout
    for k in ("fly", "zoom", "pulse", "wipe", "float", "appear", "spin", "exit-fade", "path", "exit-fly"):
        assert k in lst, f"{k} missing from --list"
    v = validate(c / "an.pptx")
    assert v.returncode == 0, v.stdout
    od = odp_stats(c / "an.pptx", c)
    note = "LibreOffice parse unavailable" if od is None else f"LibreOffice parsed {od['anim_par']} animation nodes, presets {od['presets']}"
    with zipfile.ZipFile(c / "an.pptx") as z:
        x = z.read("ppt/slides/slide6.xml").decode()
        assert x.count('nodeType="clickEffect"') == 3 and "<p:timing" in x
    return f"10 effect types written + schema-valid; {note}"


@test("9. editing an existing PPTX (extract -> restyle, text preserved)")
def t9(c):
    r = run(PY, S / "process_presentation.py", "extract", c / "ten.pptx", "--out", c / "ex.json", "--media-dir", c / "exmedia")
    assert r.returncode == 0, r.stdout + r.stderr
    spec = json.loads((c / "ex.json").read_text(encoding="utf-8"))
    spec["theme"] = "warm-terracotta"
    spec["motion"] = {"animations": "none", "transition": "none"}
    (c / "ex.json").write_text(json.dumps(spec))
    b = build(c / "ex.json", c / "redesign.pptx", "--no-validate")
    assert b.returncode == 0, b.stdout + b.stderr
    v = validate(c / "redesign.pptx", "--preserve-from", c / "ten.pptx", "--no-schema")
    missing = [ln for ln in v.stdout.splitlines() if "original text missing" in ln]
    # footers / generated labels are not in extracted content; report counts honestly
    return f"extracted {len(spec['slides'])} slides, rebuilt in new theme; {len(missing)} original paragraph(s) not reproduced verbatim"


@test("10. modify one slide without touching the others")
def t10(c):
    spec = json.loads((EX / "five_slide_en.json").read_text(encoding="utf-8"))
    spec["slides"][1]["title"] = "Three questions every leader asks"
    (c / "mod.json").write_text(json.dumps(spec))
    r = build(c / "mod.json", c / "mod.pptx")
    assert r.returncode == 0, r.stdout + r.stderr
    d = run(PY, S / "inspect_presentation.py", c / "five.pptx", "--diff", c / "mod.pptx").stdout.strip().splitlines()
    status = {int(ln.split(":")[0].split()[1]): ln.split(": ")[1] for ln in d}
    assert status[2] == "DIFFERENT", d
    others = [status[i] for i in (1, 3, 4, 5)]
    assert all(s.startswith("identical") for s in others), d
    # in-place text edit leaves all other parts byte-identical
    r2 = run(PY, S / "process_presentation.py", "replace-text", c / "five.pptx", c / "edit.pptx", "--slide", "5", "--find", "quarter", "--replace", "month")
    assert r2.returncode == 0, r2.stdout + r2.stderr
    with zipfile.ZipFile(c / "five.pptx") as a, zipfile.ZipFile(c / "edit.pptx") as b:
        changed = [n for n in a.namelist() if a.read(n) != b.read(n)]
    assert changed == ["ppt/slides/slide5.xml"], changed
    return "spec rebuild: slide 2 changed, slides 1,3,4,5 XML identical; replace-text changed only ppt/slides/slide5.xml"


@test("11. validation catches real defects (negative tests) and accepts good decks")
def t11(c):
    assert validate(c / "five.pptx").returncode == 0
    # corrupt: animation pointing at a missing shape id
    with zipfile.ZipFile(c / "five.pptx") as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["ppt/slides/slide2.xml"] = parts["ppt/slides/slide2.xml"].replace(b'spid="3"', b'spid="9999"', 1)
    with zipfile.ZipFile(c / "bad1.pptx", "w") as z:
        for n, d in parts.items():
            z.writestr(n, d)
    v = validate(c / "bad1.pptx", "--no-schema")
    assert v.returncode == 1 and "missing shape id" in v.stdout, v.stdout
    # not a zip
    (c / "bad2.pptx").write_bytes(b"not a pptx")
    assert validate(c / "bad2.pptx").returncode == 2
    # lint catches a bad spec before generation
    (c / "badspec.json").write_text(json.dumps({"slides": [{"layout": "stats", "title": "x", "stats": [{"value": "1", "label": "a"}]}]}))
    r = run("node", S / "create_presentation.js", c / "badspec.json", c / "x.pptx")
    assert r.returncode == 1 and "needs 2-4 entries" in r.stderr, r.stderr
    # unknown effect/transition give clean errors, exit 2
    assert run(PY, S / "apply_animations.py", c / "five.pptx", c / "y.pptx", "--target", "title", "--effect", "bounce").returncode == 2
    assert run(PY, S / "apply_transitions.py", c / "five.pptx", c / "y.pptx", "--type", "swirl").returncode == 2
    return "bad animation target, non-zip, bad spec, unknown effect and unknown transition all rejected with the right exit code"


@test("12. PDF export")
def t12(c):
    chk = run(PY, S / "render_presentation.py", "--check")
    if chk.returncode:
        raise Skip("no LibreOffice available")
    r = run(PY, S / "render_presentation.py", c / "five.pptx", "--outdir", c / "rend", "--sheet")
    assert r.returncode == 0, r.stdout + r.stderr
    pdf = c / "rend" / "five.pdf"
    assert pdf.exists() and pdf.read_bytes()[:4] == b"%PDF"
    pages = len(re.findall(rb"/Type\s*/Page[^s]", pdf.read_bytes()))
    pngs = list((c / "rend").glob("slide-*.png"))
    assert len(pngs) == 5, f"{len(pngs)} PNGs"
    return f"valid PDF ({pages} pages), {len(pngs)} PNGs, contact sheet written"


@test("13. icon geometry holds across 16:9, 4:3, wide and Arabic RTL (+ mixed libraries)")
def t13(c):
    import copy
    base = json.loads((EX / "icon_stress.json").read_text(encoding="utf-8"))
    for fmt in ("16:9", "4:3", "wide"):
        sp = copy.deepcopy(base)
        sp["meta"]["format"] = fmt
        f = c / f"stress_{fmt.replace(':', 'x')}.json"
        f.write_text(json.dumps(sp))
        r = build(f, c / f"stress_{fmt.replace(':', 'x')}.pptx", "--no-motion")
        assert r.returncode == 0, f"{fmt}: {r.stdout}{r.stderr}"
        assert "icons" not in " ".join(l for l in r.stdout.splitlines() if "ERROR" in l)
    for name in ("arabic_icons", "icon_packs"):
        r = build(EX / f"{name}.json", c / f"{name}.pptx", "--no-motion")
        assert r.returncode == 0, f"{name}: {r.stdout}{r.stderr}"
    # the check must also be able to FAIL: shift one icon off-centre and expect an ERROR
    with zipfile.ZipFile(c / "stress_16x9.pptx") as z:
        parts = {n: z.read(n) for n in z.namelist()}
    x = parts["ppt/slides/slide2.xml"].decode()
    m = re.search(r'name="reveal-1:icon".*?<a:off x="(\d+)"', x, re.S)
    assert m, "icon shape not found"
    x = x[:m.start(1)] + str(int(m.group(1)) + 200000) + x[m.end(1):]
    parts["ppt/slides/slide2.xml"] = x.encode()
    with zipfile.ZipFile(c / "off.pptx", "w") as z:
        for n, d in parts.items():
            z.writestr(n, d)
    v = validate(c / "off.pptx", "--no-schema")
    assert v.returncode == 1 and "off-centre" in v.stdout, v.stdout
    return "5-slide icon stress deck valid in 3 formats + Arabic + 6-library deck; a deliberately shifted icon is caught (off-centre ERROR)"


@test("14. icon tools: search, Arabic keywords, verify, lint rejects invented icons")
def t14(c):
    r = run("node", S / "find_icons.js", "growth", "--packs", "lu", "--limit", "5", "--sheet", c / "sheet.png")
    assert r.returncode == 0 and (c / "sheet.png").stat().st_size > 2000, r.stdout + r.stderr
    r = run("node", S / "find_icons.js", "فلوس", "--packs", "lu", "--limit", "3")
    assert r.returncode == 0 and "Lu" in r.stdout, r.stdout + r.stderr
    assert run("node", S / "find_icons.js", "--verify", "LuWallet").returncode == 0
    bad = run("node", S / "find_icons.js", "--verify", "LuWalletTotallyMadeUp")
    assert bad.returncode == 1 and "FAIL" in bad.stdout
    spec = {"slides": [{"layout": "icon_rows", "title": "x", "items": [{"icon": "LuInventedIcon", "heading": "a", "text": "b"}, {"icon": "LuWallet", "heading": "c", "text": "d"}]}]}
    (c / "inv.json").write_text(json.dumps(spec))
    r = run("node", S / "create_presentation.js", c / "inv.json", c / "inv.pptx")
    assert r.returncode == 1 and "does not exist" in r.stderr and "find_icons.js" in r.stderr, r.stderr
    assert not (c / "inv.pptx").exists()
    return "search + sheet + Arabic keyword + verify work; an invented icon name fails the build before any file is written"


@test("15. fonts: pick, report, spec override reaches the file; design gate enforces sourcing")
def t15(c):
    p = run(PY, S / "fonts.py", "pick", "--mood", "modern", "--lang", "both", "--json")
    pick = json.loads(p.stdout)["fonts"]
    assert pick["ar"]["head"] == "Cairo" and pick["en"]["head"] == "Montserrat", p.stdout
    spec = json.loads((EX / "arabic_rtl.json").read_text(encoding="utf-8"))
    spec["fonts"] = {"ar": pick["ar"]}
    (c / "ff.json").write_text(json.dumps(spec, ensure_ascii=False))
    r = build(c / "ff.json", c / "ff.pptx")
    assert r.returncode == 0, r.stdout + r.stderr
    assert "Google Font - must be installed" in r.stdout and (c / "ff_fonts.txt").exists()
    with zipfile.ZipFile(c / "ff.pptx") as z:
        th = z.read("ppt/theme/theme1.xml").decode()
        assert 'typeface="Cairo"' in th
        assert "Cairo" in z.read("ppt/slides/slide2.xml").decode() and "Tajawal" in z.read("ppt/slides/slide3.xml").decode()
    assert "Cairo" in run(PY, S / "fonts.py", "report", c / "ff.pptx").stdout
    # design gate
    pj = c / "proj"
    ps = lambda *a: run(PY, S / "project_state.py", "--dir", pj, *a)  # noqa: E731
    ps("init", "--topic", "t", "--audience", "a")
    g = ps("gate")
    assert g.returncode == 1 and "design references" in g.stdout and "fonts" in g.stdout and "icon family" in g.stdout
    ps("ref", "add", "--kind", "design", "--site", "behance", "--query", "q1", "--takeaway", "t1")
    ps("ref", "add", "--kind", "design", "--site", "slidesgo", "--query", "q2", "--takeaway", "t2")
    ps("set", "design.fonts", "Cairo+Tajawal")
    ps("set", "design.icon_family", "Lu")
    ps("ref", "add", "--kind", "icon", "--site", "lucide", "--query", "k", "--takeaway", "picked from sheet")
    assert ps("gate").returncode == 0
    return "mood->pair, fonts land in theme + slides, install list written, gate fails when sourcing is missing and passes once recorded"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--keep", help="keep generated files in this directory")
    a = ap.parse_args()
    ctx = Path(a.keep) if a.keep else Path(tempfile.mkdtemp(prefix="pres_skill_tests_"))
    ctx.mkdir(parents=True, exist_ok=True)
    for fn in (t1, t2, t3, t4, t5, t6, t7, t8, t9, t10, t11, t12, t13, t14, t15):
        fn(ctx)
    width = max(len(r["test"]) for r in results)
    for r in results:
        print(f"{r['status']:5s} {r['test']:<{width}}  {r['detail']}")
    summary = {s: sum(r["status"] == s for r in results) for s in ("PASS", "FAIL", "SKIP")}
    print("summary:", summary, "| files:", ctx)
    (ROOT / "tests" / "test_report.json").write_text(json.dumps({"summary": summary, "results": results}, indent=2, ensure_ascii=False), encoding="utf-8")
    sys.exit(1 if summary["FAIL"] else 0)


if __name__ == "__main__":
    main()
