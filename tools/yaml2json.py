#!/usr/bin/env python3
"""Merge content/days-*.yaml into one JSON list and check each day's fields."""
import glob
import json
import sys
import yaml

REQUIRED = ["day", "title", "hook", "goals", "why", "concepts", "labs", "do", "avoid", "cheat", "quiz", "challenge", "deliver"]

import re
days = []
for f in sorted(glob.glob("content/days-*.yaml")):
    for n, ln in enumerate(open(f, encoding="utf-8"), 1):
        if re.match(r"^\s*(- |[a-z]+: )(?![\"'])", ln) and " #" in ln and "code:" not in ln:
            sys.exit(f"{f}:{n}: ' #' starts a YAML comment and cuts the text — quote the line: {ln.strip()}")
for f in sorted(glob.glob("content/days-*.yaml")):
    try:
        data = yaml.safe_load(open(f, encoding="utf-8"))
    except yaml.YAMLError as e:
        sys.exit(f"YAML error in {f}: {e}")
    for d in data:
        missing = [k for k in REQUIRED if k not in d]
        if missing:
            sys.exit(f"{f} day {d.get('day')}: missing {missing}")
        bad = []
        def strs(where, xs):
            for x in xs or []:
                if not isinstance(x, str):
                    bad.append(f"{where}: {x!r}")
        for k in ["goals", "why", "do", "avoid", "cheat", "quiz"]:
            strs(k, d[k])
        for k in ["title", "hook", "challenge", "deliver"]:
            strs(k, [d[k]])
        for c in d["concepts"]:
            for k in ["points", "cards", "steps", "rows", "left", "right", "labels", "head"]:
                if k in c:
                    strs(f"concept '{c.get('title')}'.{k}", c[k])
            strs("concept title", [c.get("title"), c.get("key", "")])
        for lab in d["labs"]:
            strs("lab", [lab.get("title"), lab.get("goal", ""), lab.get("code")])
        for c in d["concepts"]:
            if "rows" in c:
                for r in c["rows"]:
                    n = len(str(r).split(c.get("sep", " | ")))
                    if n != len(c["head"]):
                        bad.append(f"table '{c['title']}' row has {n} cells, header has {len(c['head'])}: {r}")
        if bad:
            sys.exit(f"{f} day {d['day']}: non-string items (quote them):\n  " + "\n  ".join(bad))
        days.append(d)
seen = sorted(d["day"] for d in days)
dupes = {x for x in seen if seen.count(x) > 1}
if dupes:
    sys.exit(f"duplicate days: {dupes}")
cur = yaml.safe_load(open("content/curriculum.yaml", encoding="utf-8"))
out = {"days": days, "curriculum": cur}
json.dump(out, open(sys.argv[1] if len(sys.argv) > 1 else "build/content.json", "w"), ensure_ascii=False)
print(f"{len(days)} days: {seen[:3]}...{seen[-3:]}")
