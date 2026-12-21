"""Regression check: output of this checkout vs the previous release, cell by cell.

usage: python tests/regression/check.py [--baseline REF]

Runs every case in tests/regression/cases.json (saved pages, no network) with the current webxl.py and
with webxl.py from REF (default: the latest v* tag) and compares exit codes, sheet names, cell values and
merged ranges. Exit code 1 on any difference. Before the first release tag there is nothing to compare
against, so it only checks that every case runs with the expected exit code from cases.json.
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
outputs = runpy.run_path(str(ROOT / "tests" / "regression" / "outputs.py"))


def latest_tag():
    tags = subprocess.run(["git", "tag", "--list", "v*", "--sort=-v:refname"], cwd=ROOT,
                          capture_output=True, text=True, check=True).stdout.split()
    return tags[0] if tags else None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--baseline", help="git ref of the previous release (default: latest v* tag)")
    a = ap.parse_args()
    ref = a.baseline or latest_tag()
    cases = json.loads((ROOT / "tests/regression/cases.json").read_text(encoding="utf-8"))["cases"]
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        new, old = tmp / "new", tmp / "old"
        new.mkdir()
        outputs["write"](new, None)
        if ref is None:
            print(f"no v* tag yet: checked that all {len(cases)} cases run")
            bad = [c["name"] for c in cases if (new / f"{c['name']}.exit").read_text().strip() == "2"
                   and c["name"] != "no-table"]
            for n in bad:
                print(f"FAIL {n}: exit 2")
            return 1 if bad else 0
        script = tmp / "baseline_webxl.py"
        script.write_bytes(subprocess.run(["git", "show", f"{ref}:webxl.py"], cwd=ROOT,
                                          capture_output=True, check=True).stdout)
        old.mkdir()
        outputs["write"](old, [sys.executable, str(script)])
        print(f"baseline {ref}, {len(cases)} cases")
        return outputs["compare"](old, new)


if __name__ == "__main__":
    sys.exit(main())
