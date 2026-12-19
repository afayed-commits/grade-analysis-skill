#!/usr/bin/env python3
"""Build both sample workbooks (Arabic RTL + English LTR) and validate them.

Exit 0 = pass. Also checks language auto-detection and --lang override.
"""
import json
import os
import subprocess
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def run(*args):
    r = subprocess.run([sys.executable, *args], capture_output=True, text=True)
    print(r.stdout.strip())
    if r.returncode != 0:
        print(r.stderr.strip())
        sys.exit(r.returncode)


build = os.path.join(ROOT, "scripts/build_analysis.py")
check = os.path.join(ROOT, "scripts/self_check.py")
ar_in = os.path.join(ROOT, "examples/sample-input.json")
en_in = os.path.join(ROOT, "examples/sample-input-en.json")

with tempfile.TemporaryDirectory() as tmp:
    ar_out = os.path.join(tmp, "sample-ar.xlsx")
    run(build, ar_in, ar_out)
    run(check, ar_out, "--lang", "ar")

    en_out = os.path.join(tmp, "sample-en.xlsx")
    run(build, en_in, en_out)
    run(check, en_out, "--lang", "en")
    run(check, en_out)  # auto-detect English

    # Auto-detection: English input without an explicit language field
    data = json.load(open(en_in, encoding="utf-8"))
    del data["meta"]["language"]
    auto_in = os.path.join(tmp, "en-nolang.json")
    json.dump(data, open(auto_in, "w", encoding="utf-8"))
    auto_out = os.path.join(tmp, "en-auto.xlsx")
    run(build, auto_in, auto_out)
    run(check, auto_out, "--lang", "en")

    # Explicit --lang override wins over the input language
    override_out = os.path.join(tmp, "override.xlsx")
    run(build, ar_in, override_out, "--lang", "en")
    run(check, override_out, "--lang", "en")

print("ALL TESTS PASS (ar RTL + en LTR)")
