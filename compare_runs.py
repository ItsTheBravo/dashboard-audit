"""
Compares a re-check run with the original run, for the models the re-check queried again.

Usage: py compare_runs.py runs\\2026-11-13 runs\\2026-11-13-recheck

A finding is matched on dashboard, check and object (plus the start of the finding text when there's no object), so a
finding whose counts changed but whose fault remains still counts as present. Writes recheck.json into the re-check folder:
gone (fixed or no longer seen), still (present in both) and new (only in the re-check).
"""
from __future__ import annotations

import json
import sys
from pathlib import Path


def key(f):
    obj = (f.get("object") or "").strip().lower()
    return (f["model"].strip().lower(), f["check"].strip().lower(), obj or f["finding"][:60].strip().lower())


def requeried(recheck: Path, original: Path):
    """Models whose raw file in the re-check differs from the original's, i.e. queried again."""
    names = set()
    for p in (recheck / "raw").glob("*.json"):
        old = original / "raw" / p.name
        if not old.exists() or old.read_bytes() != p.read_bytes():
            names.add(json.loads(p.read_text(encoding="utf-8"))["model"]["name"].strip().lower())
    return names


def main():
    original, recheck = Path(sys.argv[1]), Path(sys.argv[2])
    models = requeried(recheck, original)
    old = [f for f in json.loads((original / "findings.json").read_text(encoding="utf-8"))
           if any(m in f["model"].strip().lower() for m in models)]
    new = [f for f in json.loads((recheck / "findings.json").read_text(encoding="utf-8"))
           if any(m in f["model"].strip().lower() for m in models)]
    new_keys = {key(f) for f in new}
    old_keys = {key(f) for f in old}
    result = {
        "models": sorted(models),
        "gone": [{"id": f["id"], "severity": f["severity"], "model": f["model"], "check": f["check"], "object": f.get("object", ""),
                  "finding": f["finding"]} for f in old if key(f) not in new_keys],
        "still": [{"id": f["id"], "severity": f["severity"], "model": f["model"], "check": f["check"], "object": f.get("object", ""),
                   "finding": f["finding"]} for f in old if key(f) in new_keys],
        "new": [{"id": f["id"], "severity": f["severity"], "model": f["model"], "check": f["check"], "object": f.get("object", ""),
                 "finding": f["finding"]} for f in new if key(f) not in old_keys],
    }
    (recheck / "recheck.json").write_text(json.dumps(result, indent=1), encoding="utf-8")
    print(f"Re-queried: {', '.join(result['models']) or '(none)'}")
    for part in ("gone", "still", "new"):
        print(f"{part}: {len(result[part])}")
        for f in result[part]:
            if f["severity"] in ("Critical", "High", "Medium"):
                print(f"  {f['id']} {f['severity']:8} {f['model'][:34]:34} {f['check'][:40]:40} {str(f['object'])[:40]}")


if __name__ == "__main__":
    main()
