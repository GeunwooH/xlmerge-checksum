"""Write the output of every regression case to a folder, or compare two such folders.

usage: python tests/regression/outputs.py write DIR [--cmd EXE]
       python tests/regression/outputs.py compare DIR_A DIR_B

`write` runs every case in tests/regression/cases.json with xlmerge.py under this Python or, with
--cmd, another build of the same CLI (e.g. the Windows xlmerge.exe). Each case gives <name>.xlsx
plus <name>.exit (exit code and last error line).
`compare` checks both folders file by file: exit codes, sheet names, cell values and merged ranges
(tools/compare_xlsx.py). Exit code 1 on any difference or on a file present in only one folder.
The windows-exe workflow uses it to show the .exe writes the same workbooks as the Linux CLI.
"""
import argparse
import json
import runpy
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
cells = runpy.run_path(str(ROOT / "tools" / "compare_xlsx.py"))["cells"]


def write(out, cmd):
    cases = json.loads((ROOT / "tests/regression/cases.json").read_text(encoding="utf-8"))["cases"]
    out = out.resolve()
    out.mkdir(parents=True, exist_ok=True)
    base = cmd or [sys.executable, str(ROOT / "xlmerge.py")]
    for case in cases:
        args = [str(ROOT / a) if a.endswith(".json") else a for a in case.get("args", [])]
        r = subprocess.run([*base, str(out / f"{case['name']}.xlsx"), *[str(ROOT / i) for i in case["inputs"]], *args],
                           cwd=ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace")
        last = (r.stderr or "").strip().splitlines()[-1:] if r.returncode else []
        (out / f"{case['name']}.exit").write_text(f"{r.returncode} {' '.join(last)}".strip() + "\n", encoding="utf-8")
        print(f"{case['name']}: exit {r.returncode}")
    return 0


def compare(a, b):
    names = sorted({p.name for d in (a, b) for p in d.iterdir()})
    failed = False
    for n in names:
        pa, pb = a / n, b / n
        if not (pa.exists() and pb.exists()):
            print(f"FAIL {n}: only in {a if pa.exists() else b}")
            failed = True
        elif n.endswith(".exit"):
            ta, tb = pa.read_text(encoding="utf-8").strip(), pb.read_text(encoding="utf-8").strip()
            if ta != tb:
                print(f"FAIL {n}: {ta} != {tb}")
            failed |= ta != tb
        else:
            (sa, ca, ma), (sb, cb, mb) = cells(pa), cells(pb)
            diff = sorted(k for k in set(ca) | set(cb) if ca.get(k) != cb.get(k))
            ok = sa == sb and not diff and ma == mb
            print(f"{'ok  ' if ok else 'FAIL'} {n}: sheets {len(sb)}, cells {len(cb)}, diff {len(diff)}"
                  + ("" if ma == mb else ", merged ranges differ") + ("" if sa == sb else f", sheets {sa} -> {sb}"))
            for k in diff[:10]:
                print(f"     {k[0]}!{k[1]}: {ca.get(k)!r} -> {cb.get(k)!r}")
            failed |= not ok
    print(f"{len([n for n in names if n.endswith('.xlsx')])} workbooks, " + ("FAILED" if failed else "PASSED"))
    return 1 if failed or not names else 0


def main():
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="mode", required=True)
    w = sub.add_parser("write")
    w.add_argument("dir", type=Path)
    w.add_argument("--cmd", help="CLI to run instead of xlmerge.py, e.g. dist/xlmerge/xlmerge.exe")
    c = sub.add_parser("compare")
    c.add_argument("a", type=Path)
    c.add_argument("b", type=Path)
    a = ap.parse_args()
    if a.mode == "write":
        return write(a.dir, [str(Path(a.cmd).resolve())] if a.cmd else None)
    return compare(a.a, a.b)


if __name__ == "__main__":
    sys.exit(main())
