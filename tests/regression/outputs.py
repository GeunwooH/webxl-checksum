"""Write the output of every regression case to a folder, or compare two such folders.

usage: python tests/regression/outputs.py write DIR [--cmd EXE]
       python tests/regression/outputs.py compare DIR_A DIR_B

`write` runs every case in tests/regression/cases.json with webxl.py under this Python or, with --cmd,
another build of the same CLI (e.g. the Windows webxl.exe). Each case gives <name>.xlsx (when one is
written) plus <name>.exit (exit code). Inputs are saved pages, so nothing touches the network.
`compare` checks both folders file by file: exit codes, sheet names, cell values and merged ranges.
Cells holding the source path are compared by file name only, since the folders differ per machine.
"""
import argparse
import json
import re
import runpy
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
cells = runpy.run_path(str(ROOT / "tools" / "compare_xlsx.py"))["cells"]


def run_case(base, case, out_xlsx):
    args = [str(ROOT / a) if a.endswith(".json") else a for a in case.get("args", [])]
    r = subprocess.run([*base, str(out_xlsx), *[str(ROOT / i) for i in case["inputs"]], *args], cwd=ROOT,
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    return r.returncode


def normalized(path):
    sheets, values, merges = cells(path)
    norm = {}
    for k, v in values.items():
        if isinstance(v, str) and (str(ROOT) in v or v.endswith(".html")):
            v = Path(v.replace("\\", "/")).name
        elif isinstance(v, str) and "webxl-checksum/" in v:
            # The fetching-rules cell carries the User-Agent, whose version changes with every release.
            v = re.sub(r"webxl-checksum/[0-9][^ ]*", "webxl-checksum/<version>", v)
        norm[k] = v
    return sheets, norm, merges


def write(out, cmd):
    cases = json.loads((ROOT / "tests/regression/cases.json").read_text(encoding="utf-8"))["cases"]
    out = out.resolve()
    out.mkdir(parents=True, exist_ok=True)
    base = cmd or [sys.executable, str(ROOT / "webxl.py")]
    for case in cases:
        code = run_case(base, case, out / f"{case['name']}.xlsx")
        (out / f"{case['name']}.exit").write_text(f"{code}\n", encoding="utf-8")
        print(f"{case['name']}: exit {code}")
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
            (sa, ca, ma), (sb, cb, mb) = normalized(pa), normalized(pb)
            diff = sorted(k for k in set(ca) | set(cb) if ca.get(k) != cb.get(k))
            ok = sa == sb and not diff and ma == mb
            print(f"{'ok  ' if ok else 'FAIL'} {n}: sheets {len(sb)}, cells {len(cb)}, diff {len(diff)}")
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
    w.add_argument("--cmd", help="CLI to run instead of webxl.py, e.g. dist/webxl/webxl.exe")
    c = sub.add_parser("compare")
    c.add_argument("a", type=Path)
    c.add_argument("b", type=Path)
    a = ap.parse_args()
    if a.mode == "write":
        return write(a.dir, [str(Path(a.cmd).resolve())] if a.cmd else None)
    return compare(a.a, a.b)


if __name__ == "__main__":
    sys.exit(main())
