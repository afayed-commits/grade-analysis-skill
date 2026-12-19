#!/usr/bin/env python3
"""Acceptance tests: missing/invalid grades + live remediation plan.

Builds dummy workbooks, edits cells with openpyxl (paste-bypass simulation),
recalculates the SAME workbook with LibreOffice headless, and asserts the
computed values (formula presence alone is not proof).
Run: python tests/test_acceptance.py   (needs xlsxwriter, openpyxl, soffice)
"""
import json
import os
import subprocess
import sys
import tempfile

from openpyxl import load_workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BUILD = os.path.join(ROOT, "scripts/build_analysis.py")
RESULTS = []


def check(name, expected, actual):
    ok = expected == actual
    RESULTS.append(ok)
    print(f"{'PASS' if ok else 'FAIL'} {name}: expected={expected!r} actual={actual!r}")


def check_close(name, expected, actual, tol=1e-9):
    ok = actual is not None and abs(expected - actual) <= tol
    RESULTS.append(ok)
    print(f"{'PASS' if ok else 'FAIL'} {name}: expected={expected!r} actual={actual!r}")


def build(tmp, name, data):
    src = os.path.join(tmp, name + ".json")
    out = os.path.join(tmp, name + ".xlsx")
    json.dump(data, open(src, "w", encoding="utf-8"), ensure_ascii=False)
    r = subprocess.run([sys.executable, BUILD, src, out],
                       capture_output=True, text=True)
    if r.returncode != 0:
        print(r.stdout, r.stderr)
        sys.exit(1)
    return out


def recalc(tmp, path):
    """Edit-then-recalculate with LibreOffice; return data_only workbook."""
    outdir = tempfile.mkdtemp(dir=tmp)
    env = dict(os.environ, HOME=tmp)
    r = subprocess.run(
        ["soffice", "--headless", "--norestore", "--convert-to", "xlsx",
         "--outdir", outdir, path],
        capture_output=True, text=True, env=env, timeout=180)
    if r.returncode != 0:
        print(r.stdout, r.stderr)
        sys.exit(1)
    converted = os.path.join(outdir, os.path.basename(path))
    return load_workbook(converted, data_only=True)


def find(ws, text):
    for row in ws.iter_rows():
        for c in row:
            if c.value == text:
                return c
    raise AssertionError(f"{text!r} not found in {ws.title}")


def edit(path, edits):
    wb = load_workbook(path)
    for sheet, cell, value in edits:
        wb[sheet][cell] = value
    wb.save(path)


def ten_q(lang="ar"):
    if lang == "ar":
        return [{"id": f"س{i+1}", "text": f"سؤال {i+1}",
                 "skill": "مهارة أ" if i < 5 else "مهارة ب",
                 "bloom": "تذكر", "difficulty": "سهل", "max": 1}
                for i in range(10)]
    return [{"id": f"Q{i+1}", "text": f"Question {i+1}",
             "skill": "Skill A" if i < 5 else "Skill B",
             "bloom": "Remember", "difficulty": "Easy", "max": 1}
            for i in range(10)]


with tempfile.TemporaryDirectory() as tmp:
    # ---- Case 1: 7/7 recorded of 10 -> Incomplete; rest as 0 -> 70% ----
    data = {"meta": {"subject": "العلوم", "grade": "رابع", "class": "1",
                     "exam_title": "اختبار", "teacher": "معلم", "language": "ar"},
            "settings": {"mastery_threshold": 0.6},
            "questions": ten_q(),
            "students": [{"name": "طالب 1",
                          "scores": [1, 1, 1, 1, 1, 1, 1, None, "-", None]},
                         {"name": "طالب 2",
                          "scores": [0.5, 1, 0, 1, 0.5, 1, 0, 1, 0.5, 1]}]}
    path = build(tmp, "case1", data)
    wb = recalc(tmp, path)
    entry, students = wb["إدخال الدرجات"], wb["الطلاب"]
    check("ar incomplete percent (entry)", "غير مكتمل", entry["M3"].value)
    check("ar recorded count (entry)", "7/10", entry["N3"].value)
    check("ar incomplete percent (students)", "غير مكتمل", students["C3"].value)
    check("ar recorded count (students)", "7/10", students["D3"].value)
    check("ar incomplete status", "غير مكتمل", students["E3"].value)
    check_close("fractional grades total", 6.5, entry["L4"].value)
    check_close("fractional percent", 0.65, entry["M4"].value)
    # question 8 average excludes blank/'-': only student2's 1 counts
    qa = wb["تحليل الأسئلة"]
    q8 = find(qa, "س8").row
    check_close("question avg excludes missing", 1.0, qa.cell(q8, 7).value)
    # now record the rest as zero in the SAME workbook and recalculate
    edit(path, [("إدخال الدرجات", "I3", 0), ("إدخال الدرجات", "J3", 0),
                ("إدخال الدرجات", "K3", 0)])
    wb = recalc(tmp, path)
    check_close("rest recorded as 0 -> 70%", 0.7, wb["إدخال الدرجات"]["M3"].value)
    check("recorded count after zeros", "10/10", wb["إدخال الدرجات"]["N3"].value)
    check_close("students 70%", 0.7, wb["الطلاب"]["C3"].value)

    # ---- Case 2: JSON rejection (300 on max 3, text, negative) ----
    for label, bad in [("300 on max 3", 300), ("non-numeric", "abc"),
                       ("negative", -1)]:
        d = json.loads(json.dumps(data))
        d["questions"][0]["max"] = 3
        d["students"][0]["scores"][0] = bad
        src = os.path.join(tmp, "bad.json")
        json.dump(d, open(src, "w", encoding="utf-8"), ensure_ascii=False)
        r = subprocess.run([sys.executable, BUILD, src,
                            os.path.join(tmp, "bad.xlsx")],
                           capture_output=True, text=True)
        ok = r.returncode != 0 and "Invalid score" in r.stderr
        RESULTS.append(ok)
        print(f"{'PASS' if ok else 'FAIL'} JSON rejects {label}: "
              f"exit={r.returncode} stderr={r.stderr.strip()!r}")

    # ---- Case 3: paste-bypass invalid values in sheet ----
    d = {"meta": {"subject": "Science", "grade": "4", "class": "1",
                  "exam_title": "Quiz", "teacher": "Teacher", "language": "en"},
         "settings": {"mastery_threshold": 0.6},
         "questions": [{"id": "Q1", "text": "q1", "skill": "Skill A",
                        "bloom": "Remember", "difficulty": "Easy", "max": 3},
                       {"id": "Q2", "text": "q2", "skill": "Skill A",
                        "bloom": "Remember", "difficulty": "Easy", "max": 3}],
         "students": [{"name": "S1", "scores": [3, 2]},
                      {"name": "S2", "scores": [1, 1]}]}
    path = build(tmp, "case3", d)
    import zipfile
    xml = zipfile.ZipFile(path).read("xl/worksheets/sheet2.xml").decode()
    check("data validation present", True, "dataValidation" in xml)
    check("conditional invalid flag present", True, "conditionalFormatting" in xml)
    edit(path, [("Grade Entry", "B3", 300)])  # paste bypass
    wb = recalc(tmp, path)
    check("pasted 300 flagged invalid (percent)", "Invalid grade",
          wb["Grade Entry"]["E3"].value)
    check("pasted 300 status", "Invalid grade", wb["Grade Entry"]["G3"].value)
    check("students invalid", "Invalid grade", wb["Students"]["C3"].value)
    errors = [c.value for ws in wb.worksheets for row in ws.iter_rows()
              for c in row if isinstance(c.value, str) and c.value.startswith("#")]
    check("no formula errors after invalid paste", [], errors)
    # skill mastery excludes the invalid cell: (2 + 1 + 1) / (3+3+3) = 4/9
    sk = wb["Skill Analysis"]
    check_close("skill mastery excludes invalid", 4 / 9, sk["C3"].value)

    # ---- Case 4: live remediation plan (threshold + grade edits) ----
    d = {"meta": {"subject": "Science", "grade": "4", "class": "1",
                  "exam_title": "Quiz", "teacher": "Teacher", "language": "en"},
         "settings": {"mastery_threshold": 0.6},
         "questions": [{"id": "Q1", "text": "q1", "skill": "Skill70",
                        "bloom": "Remember", "difficulty": "Easy", "max": 10},
                       {"id": "Q2", "text": "q2", "skill": "SkillStrong",
                        "bloom": "Remember", "difficulty": "Easy", "max": 10}],
         "students": [{"name": f"S{i}", "scores": [7, 10]} for i in range(5)]}
    path = build(tmp, "case4", d)
    wb = recalc(tmp, path)
    plan = wb["Remediation Plan"]
    check("70% skill not in plan at 60% threshold", None, plan["B4"].value)
    check("summary: no skills below", True,
          str(plan["A2"].value).startswith("No skills below"))
    # raise threshold 60% -> 90% in the SAME workbook
    settings = load_workbook(path)["Settings"]
    thr_cell = find(settings, "Mastery threshold").offset(0, 1).coordinate
    edit(path, [("Settings", thr_cell, 0.9)])
    wb = recalc(tmp, path)
    plan = wb["Remediation Plan"]
    check("70% skill added to plan at 90% threshold", "Skill70", plan["B4"].value)
    check_close("plan mastery 70%", 0.7, plan["C4"].value)
    check("summary weakest updates", True,
          str(plan["A2"].value).startswith("Weakest skill: Skill70"))
    # edit grades: Skill70 drops to 20%, plan + summary follow
    edit(path, [("Grade Entry", f"B{3+i}", 2) for i in range(5)])
    wb = recalc(tmp, path)
    plan = wb["Remediation Plan"]
    check_close("plan mastery after grade edit", 0.2, plan["C4"].value)
    check("summary after grade edit", True, "20.0%" in str(plan["A2"].value))
    check("action text follows skill", True, "Skill70" in str(plan["D4"].value))

    # ---- Case 5: all grades missing -> insufficient data ----
    d = {"meta": {"subject": "العلوم", "grade": "رابع", "class": "1",
                  "exam_title": "اختبار", "teacher": "معلم", "language": "ar"},
         "settings": {"mastery_threshold": 0.6},
         "questions": ten_q(),
         "students": [{"name": "طالب 1", "scores": [None, "-"] * 5},
                      {"name": "طالب 2", "scores": [None] * 10}]}
    path = build(tmp, "case5", d)
    wb = recalc(tmp, path)
    check("all missing: plan summary", "البيانات غير كافية",
          wb["خطة علاجية"]["A2"].value)
    check("all missing: plan empty", None, wb["خطة علاجية"]["B4"].value)
    check("all missing: percent incomplete", "غير مكتمل",
          wb["إدخال الدرجات"]["M3"].value)
    check("all missing: recorded 0/10", "0/10", wb["إدخال الدرجات"]["N3"].value)
    sk = wb["تحليل المهارات"]
    check("skill unclassified (not mastered/weak)", True,
          str(sk["G3"].value).startswith("البيانات غير كافية"))
    check("weakest skill insufficient", "البيانات غير كافية",
          wb["الطلاب"]["F3"].value)

    # ---- Case 6: English incomplete wording ----
    d = {"meta": {"subject": "Science", "grade": "4", "class": "1",
                  "exam_title": "Quiz", "teacher": "Teacher", "language": "en"},
         "settings": {"mastery_threshold": 0.6},
         "questions": ten_q("en"),
         "students": [{"name": "S1",
                       "scores": [1, 1, 1, 1, 1, 1, 1, None, "-", None]}]}
    path = build(tmp, "case6", d)
    wb = recalc(tmp, path)
    check("en incomplete percent", "Incomplete", wb["Grade Entry"]["M3"].value)
    check("en recorded count", "7/10", wb["Grade Entry"]["N3"].value)
    check("en students incomplete", "Incomplete", wb["Students"]["C3"].value)

    # ---- Case 7: invalid mastery threshold (90 typed for 90%, etc.) ----
    WARN_EN = ("Invalid mastery threshold — enter a percentage "
               "between 0% and 100%")
    d = {"meta": {"subject": "Science", "grade": "4", "class": "1",
                  "exam_title": "Quiz", "teacher": "Teacher", "language": "en"},
         "settings": {"mastery_threshold": 0.6},
         "questions": [{"id": "Q1", "text": "q1", "skill": "Skill70",
                        "bloom": "Remember", "difficulty": "Easy", "max": 10},
                       {"id": "Q2", "text": "q2", "skill": "SkillStrong",
                        "bloom": "Remember", "difficulty": "Easy", "max": 10}],
         "students": [{"name": f"S{i}", "scores": [7, 10]} for i in range(5)]}
    path = build(tmp, "case7", d)
    import zipfile as _zf
    sxml = _zf.ZipFile(path).read("xl/worksheets/sheet1.xml").decode()
    check("threshold data validation present", True, "dataValidation" in sxml)
    settings = load_workbook(path)["Settings"]
    thr_cell = find(settings, "Mastery threshold").offset(0, 1).coordinate
    for bad_thr in (90, -0.1, 1.5):
        edit(path, [("Settings", thr_cell, bad_thr)])  # paste bypass
        wb = recalc(tmp, path)
        plan = wb["Remediation Plan"]
        check(f"threshold {bad_thr}: plan summary warns", WARN_EN, plan["A2"].value)
        check(f"threshold {bad_thr}: no misleading plan rows", None,
              plan["B4"].value)
        check(f"threshold {bad_thr}: skill status warns", WARN_EN,
              wb["Skill Analysis"]["G3"].value)
        check(f"threshold {bad_thr}: below-count blank", None,
              wb["Skill Analysis"]["D3"].value)
        check(f"threshold {bad_thr}: student status warns", WARN_EN,
              wb["Students"]["E3"].value)
        check(f"threshold {bad_thr}: settings warning row", WARN_EN,
              wb["Settings"].cell(find(wb["Settings"], "Mastery threshold").row + 1, 1).value)
        errors = [c.value for ws in wb.worksheets for row in ws.iter_rows()
                  for c in row
                  if isinstance(c.value, str) and c.value.startswith("#")]
        check(f"threshold {bad_thr}: no formula errors", [], errors)
    # error-valued threshold cell must not propagate either
    edit(path, [("Settings", thr_cell, "=NA()")])
    wb = recalc(tmp, path)
    check("threshold #N/A: plan summary warns", WARN_EN,
          wb["Remediation Plan"]["A2"].value)
    errors = [c.value for ws in wb.worksheets for row in ws.iter_rows()
              for c in row if isinstance(c.value, str)
              and c.value.startswith("#")
              and ws.title != "Settings"]
    check("threshold #N/A: no errors outside Settings", [], errors)
    # JSON: 90 rejected with a clear message
    d2 = json.loads(json.dumps(d))
    d2["settings"]["mastery_threshold"] = 90
    src = os.path.join(tmp, "badthr.json")
    json.dump(d2, open(src, "w", encoding="utf-8"), ensure_ascii=False)
    r = subprocess.run([sys.executable, BUILD, src,
                        os.path.join(tmp, "badthr.xlsx")],
                       capture_output=True, text=True)
    ok = r.returncode != 0 and "mastery_threshold" in r.stderr and "0.9" in r.stderr
    RESULTS.append(ok)
    print(f"{'PASS' if ok else 'FAIL'} JSON rejects threshold 90: "
          f"exit={r.returncode} stderr={r.stderr.strip()!r}")

    # ---- Case 8: error-valued grade cells (#N/A, #VALUE!, #DIV/0!) ----
    d = {"meta": {"subject": "Science", "grade": "4", "class": "1",
                  "exam_title": "Quiz", "teacher": "Teacher", "language": "en"},
         "settings": {"mastery_threshold": 0.6},
         "questions": [{"id": "Q1", "text": "q1", "skill": "Skill A",
                        "bloom": "Remember", "difficulty": "Easy", "max": 3},
                       {"id": "Q2", "text": "q2", "skill": "Skill A",
                        "bloom": "Remember", "difficulty": "Easy", "max": 3}],
         "students": [{"name": "S1", "scores": [3, 2]},
                      {"name": "S2", "scores": [1, 1]},
                      {"name": "S3", "scores": [2, 2]}]}
    path = build(tmp, "case8", d)
    edit(path, [("Grade Entry", "B3", "=NA()"),
                ("Grade Entry", "B4", '="x"+1'),
                ("Grade Entry", "B5", "=1/0")])
    wb = recalc(tmp, path)
    for row in (3, 4, 5):
        check(f"error grade row{row} flagged invalid", "Invalid grade",
              wb["Grade Entry"].cell(row, 5).value)
        check(f"error grade row{row} status", "Invalid grade",
              wb["Grade Entry"].cell(row, 7).value)
        check(f"error grade row{row} students invalid", "Invalid grade",
              wb["Students"].cell(row, 3).value)
    errors = [c.value for ws in wb.worksheets for row in ws.iter_rows()
              for c in row if isinstance(c.value, str)
              and c.value.startswith("#") and ws.title != "Grade Entry"]
    check("error grades: no errors outside Grade Entry", [], errors)
    # Q1 average excludes all three error cells -> blank; skill mastery
    # from Q2 only: (2+1+2)/(3+3+3) = 5/9; plan still computes
    qa = wb["Question Analysis"]
    check("error grades: Q1 average blank", None, qa["G3"].value)
    check_close("error grades: skill mastery from valid cells", 5 / 9,
                wb["Skill Analysis"]["C3"].value)
    check("error grades: plan summary computes", True,
          str(wb["Remediation Plan"]["A2"].value).startswith("Weakest skill"))

print(f"\n{sum(RESULTS)}/{len(RESULTS)} acceptance checks passed")
sys.exit(0 if all(RESULTS) else 1)
