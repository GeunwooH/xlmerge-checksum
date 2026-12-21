"""Regression check: output of this checkout vs the previous release, cell by cell.

usage: python tests/regression/check.py [--baseline REF]

Runs every case in tests/regression/cases.json with the current xlmerge.py and with xlmerge.py from
REF (default: the latest v* tag), no options beyond the case's own --rules, and compares sheet names,
cell values and merged ranges (tools/compare_xlsx.py). Exit code 1 on any difference.
If changing the default output is the point of a pull request, say so there; the reviewer decides.
"""
import argparse
import json
import runpy
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
cells = runpy.run_path(str(ROOT / "tools" / "compare_xlsx.py"))["cells"]


def latest_tag():
    tags = subprocess.run(["git", "tag", "--list", "v*", "--sort=-v:refname"], cwd=ROOT,
                          capture_output=True, text=True, check=True).stdout.split()
    if not tags:
        sys.exit("no v* tag found; fetch tags (actions/checkout with fetch-depth: 0)")
    return tags[0]


def run(script, case, out):
    cmd = [sys.executable, str(script), str(out), *[str(ROOT / i) for i in case["inputs"]]]
    args = case.get("args", [])
    cmd += [str(ROOT / a) if a.endswith(".json") else a for a in args]
    r = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace")
    return r.returncode, (r.stderr or "").strip().splitlines()[-1:] if r.returncode else []


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--baseline", help="git ref of the previous release (default: latest v* tag)")
    a = ap.parse_args()
    ref = a.baseline or latest_tag()
    cases = json.loads((ROOT / "tests/regression/cases.json").read_text(encoding="utf-8"))["cases"]
    failed = False
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        old = tmp / "baseline_xlmerge.py"
        old.write_bytes(subprocess.run(["git", "show", f"{ref}:xlmerge.py"], cwd=ROOT,
                                       capture_output=True, check=True).stdout)
        print(f"baseline {ref}, {len(cases)} cases")
        for case in cases:
            missing = [i for i in case["inputs"] if not (ROOT / i).exists()]
            if missing:
                print(f"FAIL {case['name']}: missing input {missing}")
                failed = True
                continue
            (c_old, e_old), (c_new, e_new) = (run(old, case, tmp / f"{case['name']}-old.xlsx"),
                                              run(ROOT / "xlmerge.py", case, tmp / f"{case['name']}-new.xlsx"))
            if c_old or c_new:
                same = c_old == c_new and e_old == e_new
                print(f"{'ok  ' if same else 'FAIL'} {case['name']}: exit {c_old} -> {c_new} {e_new or e_old}")
                failed |= not same
                continue
            (sa, ca, ma), (sb, cb, mb) = cells(tmp / f"{case['name']}-old.xlsx"), cells(tmp / f"{case['name']}-new.xlsx")
            diff = sorted(k for k in set(ca) | set(cb) if ca.get(k) != cb.get(k))
            ok = sa == sb and not diff and ma == mb
            print(f"{'ok  ' if ok else 'FAIL'} {case['name']}: sheets {len(sb)}, cells {len(cb)}, diff {len(diff)}"
                  + ("" if ma == mb else ", merged ranges differ") + ("" if sa == sb else f", sheets {sa} -> {sb}"))
            for k in diff[:10]:
                print(f"     {k[0]}!{k[1]}: {ca.get(k)!r} -> {cb.get(k)!r}")
            failed |= not ok
    print("FAILED" if failed else "PASSED")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
