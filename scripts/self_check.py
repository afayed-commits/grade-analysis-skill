#!/usr/bin/env python3
"""Validate a grade-analysis workbook in either language mode.

Usage: self_check.py workbook.xlsx [--lang ar|en]
Without --lang, the mode is detected from the sheet direction flags.
Arabic mode: RTL flag on every sheet, chart value axis on the RIGHT,
categories reversed. English mode: no RTL flag, value axis on the LEFT,
categories in normal order. Both: no modern functions / formula errors.
Exit code 0 = all checks pass.
"""
import re
import sys
import zipfile

MODERN = ["_xlfn", "XLOOKUP", "FILTER(", "TEXTJOIN", "ENCODEURL",
          "MAXIFS", "MINIFS", "#REF!", "#NAME?"]


def main():
    args = sys.argv[1:]
    lang = None
    if "--lang" in args:
        i = args.index("--lang")
        lang = args[i + 1] if i + 1 < len(args) else None
        args = args[:i] + args[i + 2:]
    if len(args) != 1 or lang not in (None, "ar", "en"):
        print(__doc__)
        return 2
    path = args[0]
    failures = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        sheets = sorted(n for n in names
                        if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
        rtl_flags = []
        for s in sheets:
            xml = z.read(s).decode("utf-8", "ignore")
            rtl_flags.append('rightToLeft="1"' in xml)
        detected = "ar" if any(rtl_flags) else "en"
        if lang and lang != detected:
            failures.append(f"expected lang={lang} but workbook looks {detected}")
        lang = lang or detected
        if lang == "ar":
            for s, flag in zip(sheets, rtl_flags):
                if not flag:
                    failures.append(f"{s}: missing rightToLeft")
        else:
            for s, flag in zip(sheets, rtl_flags):
                if flag:
                    failures.append(f"{s}: unexpected rightToLeft in English mode")
        charts = [n for n in names if re.match(r"xl/charts/chart\d+\.xml$", n)]
        for c in charts:
            xml = z.read(c).decode("utf-8", "ignore")
            if lang == "ar":
                if 'axPos val="r"' not in xml:
                    failures.append(f"{c}: value axis not on right (axPos=r)")
                if 'orientation val="maxMin"' not in xml:
                    failures.append(f"{c}: categories not reversed (maxMin)")
            else:
                if 'axPos val="l"' not in xml:
                    failures.append(f"{c}: value axis not on left (axPos=l)")
                if 'axPos val="r"' in xml:
                    failures.append(f"{c}: value axis on right in English mode")
                if 'orientation val="maxMin"' in xml:
                    failures.append(f"{c}: categories reversed in English mode")
            if 'crosses val="max"' in xml:
                failures.append(f"{c}: crosses=max hangs bars from top")
        formula_count = 0
        for n in names:
            if n.endswith(".xml"):
                xml = z.read(n).decode("utf-8", "ignore")
                formula_count += xml.count("<f>")
                for bad in MODERN:
                    if bad in xml:
                        failures.append(f"{n}: contains {bad}")
        if formula_count == 0:
            failures.append("no formulas found")
    if failures:
        print("FAIL")
        for f in failures:
            print(" -", f)
        return 1
    mode = "RTL, right-axis" if lang == "ar" else "LTR, left-axis"
    print(f"PASS {path}: lang={lang}, {len(sheets)} sheets {mode}, "
          f"{len(charts)} chart(s), {formula_count} formulas, "
          f"no modern functions/errors")
    return 0


if __name__ == "__main__":
    sys.exit(main())
