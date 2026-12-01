#!/usr/bin/env python3
"""Project continuity + research ledger for a presentation project (plain JSON files, no database).

A project directory holds:  project.json  research_notes.json  spec.json  revisions/rev_NNN/{spec.json,deck.pptx}

Usage (DIR defaults to ./presentation-project)
  project_state.py init   [--dir DIR] --topic T --audience A --language en|ar --slides N [--objective O]
                          [--style S] [--duration MIN] [--format 16:9|4:3|wide] [--mode hybrid|direct|approval]
  project_state.py show   [--dir DIR]
  project_state.py set    [--dir DIR] KEY VALUE         # e.g. outline_approved true, design.theme teal-trust
  project_state.py request [--dir DIR] add "make slide 3 darker" | done N | list
  project_state.py snapshot [--dir DIR] [--deck deck.pptx] [--note TEXT]   # saves spec (+deck) as revision N
  project_state.py history [--dir DIR]
  project_state.py restore [--dir DIR] N                # copies revision N's spec/deck back to the project
  project_state.py ref add    [--dir DIR] --kind design|icon|font --site SITE --query Q --takeaway T
  project_state.py ref list   [--dir DIR]
  project_state.py gate       [--dir DIR]               # design gate: exit 1 until references, fonts and icon family are recorded
  project_state.py note add   [--dir DIR] --claim C --title T --publisher P --url U [--published D]
                              [--data-date D] [--status verified|unverified|estimate|interpretation]
  project_state.py note list  [--dir DIR]
  project_state.py note check [--dir DIR]               # exit 1 if a claim lacks a URL or is unverified
  project_state.py note refs  [--dir DIR] [--out FILE]  # emit a 'references' slide JSON from verified claims

Status meanings: verified = confirmed in a primary/authoritative source; unverified = found, not yet
confirmed; estimate = someone's projection; interpretation = your inference. Never present the last
three as fact. This tool records what you tell it; it does not browse or confirm anything itself.
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from datetime import datetime, timezone
from pathlib import Path

STATUSES = ("verified", "unverified", "estimate", "interpretation")


def load(path: Path, default):
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else default


def save(path: Path, obj) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, indent=2, ensure_ascii=False), encoding="utf-8")


def now() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def cmd_init(d: Path, a):
    p = d / "project.json"
    if p.exists():
        sys.exit(f"ERROR: {p} already exists (use `set` to change it; init never overwrites)")
    save(p, {"created": now(), "requirements": {"topic": a.topic, "objective": a.objective, "audience": a.audience,
            "language": a.language, "slides": a.slides, "duration_min": a.duration, "style": a.style, "format": a.format},
            "mode": a.mode, "outline_approved": False, "outline": [], "design": {}, "animation": {},
            "current_revision": 0, "outstanding_requests": []})
    save(d / "research_notes.json", {"claims": []})
    print(f"initialised {d}")


def need_project(d: Path):
    p = d / "project.json"
    if not p.exists():
        sys.exit(f"ERROR: no project in {d} (run init first)")
    return p, json.loads(p.read_text(encoding="utf-8"))


def coerce(v: str):
    if v.lower() in ("true", "false"):
        return v.lower() == "true"
    try:
        return json.loads(v)
    except ValueError:
        return v


def cmd_set(d, a):
    p, proj = need_project(d)
    cur = proj
    keys = a.key.split(".")
    for k in keys[:-1]:
        cur = cur.setdefault(k, {})
    cur[keys[-1]] = coerce(a.value)
    save(p, proj)
    print(f"{a.key} = {json.dumps(cur[keys[-1]], ensure_ascii=False)}")


def cmd_request(d, a):
    p, proj = need_project(d)
    reqs = proj["outstanding_requests"]
    if a.action == "add":
        reqs.append({"id": max([r["id"] for r in reqs], default=0) + 1, "text": a.text, "added": now(), "done": False})
    elif a.action == "done":
        hit = [r for r in reqs if r["id"] == int(a.text)]
        if not hit:
            sys.exit(f"ERROR: no request #{a.text}")
        hit[0]["done"] = True
    save(p, proj)
    for r in reqs:
        print(f"#{r['id']} [{'x' if r['done'] else ' '}] {r['text']}")


def cmd_snapshot(d, a):
    p, proj = need_project(d)
    spec = d / "spec.json"
    if not spec.exists():
        sys.exit("ERROR: spec.json missing in project dir; nothing to snapshot")
    n = proj["current_revision"] + 1
    rd = d / "revisions" / f"rev_{n:03d}"
    rd.mkdir(parents=True)
    shutil.copyfile(spec, rd / "spec.json")
    if a.deck:
        if not Path(a.deck).exists():
            sys.exit(f"ERROR: deck {a.deck} not found")
        shutil.copyfile(a.deck, rd / "deck.pptx")
    save(rd / "meta.json", {"revision": n, "created": now(), "note": a.note or ""})
    proj["current_revision"] = n
    save(p, proj)
    print(f"saved revision {n} -> {rd}")


def cmd_history(d, a):
    for m in sorted((d / "revisions").glob("rev_*/meta.json")):
        j = json.loads(m.read_text(encoding="utf-8"))
        has = "deck" if (m.parent / "deck.pptx").exists() else "spec only"
        print(f"rev {j['revision']:>3}  {j['created']}  [{has}]  {j['note']}")


def cmd_restore(d, a):
    p, proj = need_project(d)
    rd = d / "revisions" / f"rev_{int(a.rev):03d}"
    if not rd.exists():
        sys.exit(f"ERROR: revision {a.rev} not found")
    shutil.copyfile(rd / "spec.json", d / "spec.json")
    if (rd / "deck.pptx").exists():
        shutil.copyfile(rd / "deck.pptx", d / "restored_deck.pptx")
    print(f"restored spec from revision {a.rev} (the latest approved version stays in revisions/)")


def cmd_note(d, a):
    f = d / "research_notes.json"
    data = load(f, {"claims": []})
    if a.action == "add":
        if a.status not in STATUSES:
            sys.exit(f"ERROR: status must be one of {STATUSES}")
        if a.url and not re.match(r"^https?://\S+\.\S+", a.url):
            sys.exit(f"ERROR: URL looks malformed: {a.url}")
        data["claims"].append({"id": len(data["claims"]) + 1, "claim": a.claim, "source_title": a.title, "publisher": a.publisher,
                               "url": a.url, "published": a.published, "data_date": a.data_date, "status": a.status, "added": now()})
        save(f, data)
        print(f"claim #{len(data['claims'])} recorded ({a.status})")
    elif a.action == "list":
        for c in data["claims"]:
            print(f"#{c['id']} [{c['status']}] {c['claim']}  <- {c['publisher']}, {c['source_title']} {c['url'] or '(no url)'}")
    elif a.action == "check":
        bad = 0
        for c in data["claims"]:
            probs = []
            if c["status"] != "verified":
                probs.append(f"status is '{c['status']}' (present only as estimate/interpretation, or verify it)")
            if not c["url"]:
                probs.append("no URL")
            if not c["publisher"]:
                probs.append("no publisher")
            if c["status"] == "verified" and not (c["published"] or c["data_date"]):
                probs.append("no publication or data date")
            if probs:
                bad += 1
                print(f"#{c['id']} {c['claim'][:60]!r}: " + "; ".join(probs))
        print(f"{len(data['claims'])} claim(s), {bad} with problems")
        sys.exit(1 if bad else 0)
    elif a.action == "refs":
        refs = []
        for c in data["claims"]:
            if c["status"] == "verified" and c["url"]:
                label = f"{c['publisher']}. {c['source_title']}" + (f" ({c['published'] or c['data_date']})" if (c["published"] or c["data_date"]) else "")
                if not any(r["url"] == c["url"] for r in refs):
                    refs.append({"text": label, "url": c["url"]})
        slide = {"layout": "references", "references": refs}
        out = json.dumps(slide, indent=2, ensure_ascii=False)
        if a.out:
            Path(a.out).write_text(out, encoding="utf-8")
            print(f"wrote {a.out} ({len(refs)} references from verified claims only)")
        else:
            print(out)


def cmd_ref(d, a):
    p, proj = need_project(d)
    refs = proj.setdefault("design", {}).setdefault("references", [])
    if a.action == "add":
        if not (a.site and a.query and a.takeaway):
            sys.exit("ERROR: ref add needs --site --query --takeaway (what you looked at and the principle you took from it)")
        refs.append({"kind": a.kind, "site": a.site, "query": a.query, "takeaway": a.takeaway, "added": now()})
        save(p, proj)
        print(f"reference recorded ({a.kind}: {a.site})")
    for r in refs:
        print(f"[{r['kind']}] {r['site']}: {r['query']} -> {r['takeaway']}")


def cmd_gate(d, a):
    """Design gate: the deck is not built until design references, fonts and icon family are on record."""
    p, proj = need_project(d)
    dz = proj.get("design", {})
    refs = dz.get("references", [])
    problems = []
    if sum(r["kind"] == "design" for r in refs) < 2:
        problems.append("record >= 2 design references (ref add --kind design ...): look at Behance/Dribbble/Slidesgo/SlideModel/Canva/Pinterest... for the topic and note the principle you take")
    if not dz.get("fonts"):
        problems.append("choose fonts: python3 scripts/fonts.py pick --mood ... then `set design.fonts \"Cairo+Tajawal\"` (or 'safe')")
    if not dz.get("icon_family"):
        problems.append("choose ONE icon family and record it: `set design.icon_family Lu` (find icons with scripts/find_icons.js)")
    elif not any(r["kind"] == "icon" for r in refs):
        problems.append("record how icons were chosen (ref add --kind icon --site lucide --query ... --takeaway ...)")
    for x in problems:
        print("GATE:", x)
    print("design gate: " + ("FAILED" if problems else "passed"))
    sys.exit(1 if problems else 0)


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--dir", default="presentation-project")
    sub = ap.add_subparsers(dest="cmd", required=True)
    i = sub.add_parser("init")
    for k, req in (("topic", True), ("audience", True)):
        i.add_argument(f"--{k}", required=req)
    i.add_argument("--language", default="en", choices=["en", "ar"]); i.add_argument("--slides", type=int, default=5)
    i.add_argument("--objective"); i.add_argument("--style"); i.add_argument("--duration", type=int)
    i.add_argument("--format", default="16:9", choices=["16:9", "4:3", "wide"]); i.add_argument("--mode", default="hybrid", choices=["hybrid", "direct", "approval"])
    sub.add_parser("show")
    s = sub.add_parser("set"); s.add_argument("key"); s.add_argument("value")
    r = sub.add_parser("request"); r.add_argument("action", choices=["add", "done", "list"]); r.add_argument("text", nargs="?", default="")
    sn = sub.add_parser("snapshot"); sn.add_argument("--deck"); sn.add_argument("--note")
    sub.add_parser("history")
    rs = sub.add_parser("restore"); rs.add_argument("rev")
    rf = sub.add_parser("ref"); rf.add_argument("action", choices=["add", "list"]); rf.add_argument("--kind", default="design", choices=["design", "icon", "font"])
    rf.add_argument("--site"); rf.add_argument("--query"); rf.add_argument("--takeaway")
    sub.add_parser("gate")
    n = sub.add_parser("note"); n.add_argument("action", choices=["add", "list", "check", "refs"])
    n.add_argument("--claim"); n.add_argument("--title"); n.add_argument("--publisher"); n.add_argument("--url", default="")
    n.add_argument("--published", default=""); n.add_argument("--data-date", dest="data_date", default="")
    n.add_argument("--status", default="unverified"); n.add_argument("--out")
    a = ap.parse_args()
    d = Path(a.dir)
    if a.cmd == "note" and a.action == "add" and not (a.claim and a.title and a.publisher):
        ap.error("note add needs --claim --title --publisher")
    def cmd_show(d, _a):
        print(json.dumps(need_project(d)[1], indent=2, ensure_ascii=False))

    {"init": cmd_init, "show": cmd_show, "set": cmd_set, "request": cmd_request, "snapshot": cmd_snapshot,
     "history": cmd_history, "restore": cmd_restore, "note": cmd_note, "ref": cmd_ref, "gate": cmd_gate}[a.cmd](d, a)
    return 0


if __name__ == "__main__":
    sys.exit(main())
