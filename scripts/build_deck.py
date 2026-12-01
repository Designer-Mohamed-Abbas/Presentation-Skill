#!/usr/bin/env python3
"""One-command pipeline: spec.json -> finished, validated .pptx (optionally PDF + PNG previews).

  build_deck.py SPEC.json OUT.pptx [--pdf] [--render] [--no-motion] [--no-validate]

Steps: lint+generate (create_presentation.js) -> finish (names, theme) -> transitions
       -> animations -> validate -> [render PDF/PNGs next to OUT]
Motion comes from the spec's "motion" block and per-slide "transition" / "animations" fields
(see references/ANIMATION.md). Exit code is non-zero if any step fails or validation reports errors.
"""
from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent


def run(cmd, label):
    r = subprocess.run(cmd, capture_output=True, text=True)
    out = (r.stdout + r.stderr).strip()
    print(f"[{label}] {'ok' if r.returncode == 0 else 'FAILED'}")
    if out:
        print("  " + out.replace("\n", "\n  "))
    if r.returncode != 0:
        sys.exit(r.returncode)
    return r


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("spec")
    ap.add_argument("output")
    ap.add_argument("--pdf", action="store_true", help="also export a PDF next to the output")
    ap.add_argument("--render", action="store_true", help="also write PNG previews + contact sheet")
    ap.add_argument("--no-motion", action="store_true")
    ap.add_argument("--no-validate", action="store_true")
    a = ap.parse_args()
    spec_path, out = Path(a.spec).resolve(), Path(a.output).resolve()
    if not spec_path.exists():
        print(f"ERROR: spec not found: {spec_path}", file=sys.stderr)
        return 2
    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    if not shutil.which("node"):
        print("ERROR: node is required (https://nodejs.org)", file=sys.stderr)
        return 2
    out.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as td:
        t1, t2, t3 = (Path(td) / n for n in ("a.pptx", "b.pptx", "c.pptx"))
        run(["node", str(HERE / "create_presentation.js"), str(spec_path), str(t1)], "generate")
        # one merged theme file (preset or inline theme + spec-level "fonts" override) for the finish step
        theme = spec.get("theme", "teal-trust")
        base = json.loads((HERE.parent / "assets" / "themes" / ((theme if isinstance(theme, str) else "teal-trust") + ".json")).read_text())
        if isinstance(theme, dict):
            base["colors"].update(theme.get("colors", {}))
            for lg, v in theme.get("fonts", {}).items():
                base["fonts"].setdefault(lg, {}).update(v)
            base["name"] = theme.get("name", "Custom")
        for lg, v in spec.get("fonts", {}).items():
            base["fonts"].setdefault(lg, {}).update(v)
        tf = Path(td) / "theme.json"
        tf.write_text(json.dumps(base))
        theme_arg = str(tf)
        run([sys.executable, str(HERE / "process_presentation.py"), "finish", str(t1), str(t2), "--theme", theme_arg], "finish")
        cur = t2
        if not a.no_motion:  # a missing "motion" block means the default: fade transitions + auto reveals
            run([sys.executable, str(HERE / "apply_transitions.py"), str(cur), str(t3), "--spec", str(spec_path)], "transitions")
            run([sys.executable, str(HERE / "apply_animations.py"), str(t3), str(out), "--spec", str(spec_path)], "animations")
        else:
            shutil.copyfile(cur, out)
    if not a.no_validate:
        r = subprocess.run([sys.executable, str(HERE / "validate_presentation.py"), str(out), "--spec", str(spec_path)],
                           capture_output=True, text=True)
        print("[validate] " + ("ok" if r.returncode == 0 else "ERRORS"))
        print("  " + (r.stdout + r.stderr).strip().replace("\n", "\n  "))
        if r.returncode != 0:
            return r.returncode
    fr = subprocess.run([sys.executable, str(HERE / "fonts.py"), "report", str(out)], capture_output=True, text=True)
    print("[fonts]")
    print("  " + fr.stdout.strip().replace("\n", "\n  "))
    if "must be installed" in fr.stdout or "NOT in catalog" in fr.stdout:
        out.with_name(out.stem + "_fonts.txt").write_text(fr.stdout, encoding="utf-8")
        print(f"  (list saved to {out.with_name(out.stem + '_fonts.txt')} - give it to the user)")
    if a.pdf or a.render:
        cmd = [sys.executable, str(HERE / "render_presentation.py"), str(out), "--outdir", str(out.with_suffix("")) + "_render", "--sheet"]
        if not a.render:
            cmd.append("--pdf-only")
        run(cmd, "render")
    print(f"done: {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
