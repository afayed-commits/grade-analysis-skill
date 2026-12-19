#!/usr/bin/env python3
"""Build a bilingual (Arabic RTL / English LTR) grade-analysis workbook.

Input JSON shape:
{
  "meta": {"subject": "العلوم", "grade": "ثالث متوسط", "class": "3-1",
           "exam_title": "اختبار الفصل الأول", "teacher": "اسم المعلم",
           "experimental": false, "language": "ar"},

Language: meta.language (or settings.language, or --lang ar|en) selects the
workbook language: "ar" = Arabic RTL (value axis RIGHT, categories reversed),
"en" = English LTR (value axis LEFT, normal category order). If omitted, the
language is auto-detected from the input text (Arabic script -> ar, else en).
The agent sets it from the teacher's request language; an explicit teacher
choice always wins.
  "settings": {"mastery_threshold": 0.6},
  "questions": [{"id": "س1", "text": "...", "skill": "مهارة",
                 "bloom": "تذكر", "difficulty": "سهل", "max": 1}],
  "students": [{"name": "طالب", "scores": [1, 0, null]}]
}

Rules encoded:
- XlsxWriter only (openpyxl files trigger Excel 2021 repair prompts).
- Arabic mode: every sheet right-to-left; column charts: value axis on the
  RIGHT, categories reversed (first category at the right).
- English mode: left-to-right sheets; value axis on the LEFT, categories in
  normal order. All sheet names, headers, labels and status text localized.
- Blank / "-" score = unrecorded, never zero. No national IDs anywhere.
- Designer credit is configurable (meta.teacher); blank = no credit line.
- experimental=true stamps «بيانات تجريبية» on every sheet.
- Wrap-text cells get explicit row heights fitting their full text.
- Pre-2007 formulas only (no _xlfn / #NAME? in Excel 2021).

Usage: build_analysis.py input.json output.xlsx [--lang ar|en]
"""
import json
import math
import sys

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name


STRINGS = {
    "ar": {
        "credit": "تصميم الأستاذ/ {teacher}",
        "banner": "بيانات تجريبية — ليست نتائج رسمية",
        "sheets": ["الإعدادات", "إدخال الدرجات", "تحليل الأسئلة", "مهارات الطلاب",
                   "تحليل المهارات", "الطلاب", "خطة علاجية"],
        "settings_title": "تحليل نتائج الاختبار",
        "subject": "المادة", "grade": "الصف", "class": "الفصل",
        "exam_title": "عنوان الاختبار", "teacher": "المعلم",
        "n_questions": "عدد الأسئلة", "total_marks": "الدرجة الكلية",
        "n_students": "عدد الطلاب", "threshold": "حد الإتقان",
        "note_label": "ملحوظة",
        "note": "الخلية الفارغة أو «-» تعني درجة غير مسجلة وليست صفرًا. لا تُدخل أرقام الهوية الوطنية في هذا الملف.",
        "entry_title": "إدخال الدرجات — {exam}",
        "student": "اسم الطالب", "total": "المجموع", "percent": "النسبة",
        "incomplete": "غير مكتمل", "invalid": "درجة غير صالحة",
        "recorded": "الأسئلة المسجلة", "input_status": "حالة الإدخال",
        "complete": "مكتمل", "insufficient": "البيانات غير كافية",
        "invalid_threshold": "حد الإتقان غير صالح — أدخل نسبة بين 0% و100%",
        "weakest": "أضعف مهارة: ",
        "no_weak_some": "لا توجد مهارات تحت الحد، لكن توجد مهارات بياناتها غير كافية.",
        "q_title": "تحليل الأسئلة: المهارة ومستوى الصعوبة",
        "q_heads": ["السؤال", "نص السؤال", "المهارة", "مستوى بلوم",
                    "الصعوبة المتوقعة", "الدرجة", "متوسط الطلاب",
                    "مؤشر الصعوبة", "الصعوبة الفعلية", "ملحوظة"],
        "easy": "سهل", "medium": "متوسط", "hard": "صعب",
        "ms_title": "نسبة إتقان كل طالب لكل مهارة",
        "sk_title": "تحليل المهارات: المفقودة والأكثر احتياجًا للعلاج",
        "sk_heads": ["المهارة", "عدد الأسئلة", "إتقان الفصل",
                     "طلاب دون حد الإتقان", "أولوية العلاج", "الترتيب", "الحالة"],
        "no_scores": "لا توجد درجات مسجلة",
        "mastered": "متقنة",
        "missing": "مهارة مفقودة — تحتاج علاجًا",
        "chart_series": "إتقان الفصل",
        "chart_title": "نسبة إتقان المهارات",
        "st_title": "الطلاب: النتيجة والحالة وأضعف مهارة",
        "st_heads": ["اسم الطالب", "المجموع", "النسبة", "الأسئلة المسجلة", "الحالة", "أضعف مهارة"],
        "not_recorded": "غير مسجلة",
        "student_mastered": "متقن",
        "needs_follow": "يحتاج متابعة",
        "plan_title": "الخطة العلاجية للمهارات المفقودة (مرتبة بالأولوية)",
        "plan_heads": ["الأولوية", "المهارة", "إتقان الفصل",
                       "إجراءات مقترحة", "التحقق من التحسن"],
        "no_weak": "لا توجد مهارات دون حد الإتقان — أحسنت! ركّز على الإثراء.",
        "action_pre": "إعادة شرح مهارة «",
        "action_mid": "» بأمثلة محلولة خطوة بخطوة، ثم تدريب موجّه للطلاب دون الحد (",
        "action_post": " طالبًا) في مجموعات صغيرة، وواجب قصير مركّز على المهارة نفسها.",
        "check": "اختبار قصير (3–5 أسئلة) في المهارة نفسها بعد أسبوع، ومقارنة النسبة بحد الإتقان.",
    },
    "en": {
        "credit": "Designed by {teacher}",
        "banner": "Experimental data — not official results",
        "sheets": ["Settings", "Grade Entry", "Question Analysis",
                   "Student Skills", "Skill Analysis", "Students",
                   "Remediation Plan"],
        "settings_title": "Exam Results Analysis",
        "subject": "Subject", "grade": "Grade", "class": "Class",
        "exam_title": "Exam title", "teacher": "Teacher",
        "n_questions": "Number of questions", "total_marks": "Total marks",
        "n_students": "Number of students", "threshold": "Mastery threshold",
        "note_label": "Note",
        "note": "A blank cell or \"-\" means the grade is unrecorded, not zero. Never enter national ID numbers in this file.",
        "entry_title": "Grade Entry — {exam}",
        "student": "Student name", "total": "Total", "percent": "Percent",
        "incomplete": "Incomplete", "invalid": "Invalid grade",
        "recorded": "Recorded questions", "input_status": "Input status",
        "complete": "Complete", "insufficient": "Insufficient data",
        "invalid_threshold": "Invalid mastery threshold — enter a percentage between 0% and 100%",
        "weakest": "Weakest skill: ",
        "no_weak_some": "No skills below the threshold, but some skills have insufficient data.",
        "q_title": "Question Analysis: Skill and Difficulty",
        "q_heads": ["Question", "Question text", "Skill", "Bloom level",
                    "Expected difficulty", "Marks", "Class average",
                    "Difficulty index", "Actual difficulty", "Note"],
        "easy": "Easy", "medium": "Medium", "hard": "Hard",
        "ms_title": "Each Student's Mastery of Each Skill",
        "sk_title": "Skill Analysis: Missing Skills and Remediation Priorities",
        "sk_heads": ["Skill", "Questions", "Class mastery",
                     "Students below threshold", "Remediation priority",
                     "Rank", "Status"],
        "no_scores": "No recorded grades",
        "mastered": "Mastered",
        "missing": "Missing skill — needs remediation",
        "chart_series": "Class mastery",
        "chart_title": "Skill Mastery (%)",
        "st_title": "Students: Result, Status and Weakest Skill",
        "st_heads": ["Student name", "Total", "Percent", "Recorded questions", "Status", "Weakest skill"],
        "not_recorded": "Not recorded",
        "student_mastered": "Mastered",
        "needs_follow": "Needs follow-up",
        "plan_title": "Remediation Plan for Missing Skills (by priority)",
        "plan_heads": ["Priority", "Skill", "Class mastery",
                       "Suggested actions", "Checking improvement"],
        "no_weak": "No skills below the mastery threshold — well done! Focus on enrichment.",
        "action_pre": "Re-teach the skill \"",
        "action_mid": "\" with step-by-step worked examples, then guided practice in small groups for the students below the threshold (",
        "action_post": " students), and a short homework focused on the same skill.",
        "check": "A short quiz (3-5 questions) on the same skill after one week, comparing the result with the mastery threshold.",
    },
}


def pick_language(data, cli_lang=None):
    """Explicit choice wins; else auto-detect from the input text."""
    raw = (cli_lang or data.get("meta", {}).get("language")
           or data.get("settings", {}).get("language") or "")
    raw = str(raw).strip().lower()
    if raw in ("ar", "arabic", "عربي", "العربية"):
        return "ar"
    if raw in ("en", "english", "إنجليزي", "الانجليزية", "الإنجليزية"):
        return "en"
    text = json.dumps(data, ensure_ascii=False)
    return "ar" if any("\u0600" <= ch <= "\u06ff" for ch in text) else "en"


NAVY = "1F3864"
TEAL = "0E7C7B"
LIGHT = "D9E2F3"
GOLD = "ED7D31"
RED = "C00000"
GREEN = "548235"


def is_recorded(v):
    return v is not None and v != "" and v != "-"


def validate_input(data, lang):
    """Reject invalid scores clearly; blank/'-'/null = unrecorded, 0 recorded."""
    questions = data.get("questions")
    students = data.get("students")
    if not isinstance(questions, list) or not questions:
        raise ValueError("questions must be a non-empty list")
    if not isinstance(students, list):
        raise ValueError("students must be a list")
    thr = data.get("settings", {}).get("mastery_threshold", 0.6)
    if isinstance(thr, bool) or not isinstance(thr, (int, float)) or not math.isfinite(thr) or not 0 <= thr <= 1:
        raise ValueError(
            f"Invalid mastery_threshold {thr!r}: use a fraction between 0 and 1 "
            f"(0.9 means 90%; 90 is rejected, not read as 9000%).")
    for qi, q in enumerate(questions):
        mx = q.get("max")
        if isinstance(mx, bool) or not isinstance(mx, (int, float)) or not math.isfinite(mx) or mx <= 0:
            raise ValueError(f"question {q.get('id', qi + 1)}: max must be a positive number, got {mx!r}")
    for st in students:
        scores = st.get("scores", [])
        if not isinstance(scores, list) or len(scores) > len(questions):
            raise ValueError(f"student {st.get('name', '?')}: scores must be a list of at most {len(questions)} values")
        for qi, v in enumerate(scores):
            if v is None or v == "" or v == "-":
                continue
            mx = questions[qi]["max"]
            qid = questions[qi].get("id", qi + 1)
            if isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(v):
                raise ValueError(
                    f"Invalid score for student {st.get('name', '?')}, question {qid}: {v!r}. "
                    f"Use blank, '-' or null for unrecorded, or a number from 0 to {mx}.")
            if v < 0 or v > mx:
                raise ValueError(
                    f"Invalid score for student {st.get('name', '?')}, question {qid}: {v} is outside 0..{mx}.")


def col_letter(i):
    return xl_col_to_name(i)


def wrap_height(text, width_chars, font_size=11, min_h=18):
    """Estimate row height (pt) so wrapped Arabic text fully fits."""
    if not text:
        return min_h
    lines = 0
    for part in str(text).split("\n"):
        lines += max(1, math.ceil(len(part) / max(6, width_chars * 0.95)))
    return max(min_h, lines * (font_size * 1.45))


def main():
    args = sys.argv[1:]
    cli_lang = None
    if "--lang" in args:
        i = args.index("--lang")
        cli_lang = args[i + 1] if i + 1 < len(args) else None
        args = args[:i] + args[i + 2:]
    if len(args) != 2:
        print(__doc__)
        return 2
    with open(args[0], encoding="utf-8") as f:
        data = json.load(f)
    lang = pick_language(data, cli_lang)
    try:
        validate_input(data, lang)
    except ValueError as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 2
    L = STRINGS[lang]
    rtl = lang == "ar"
    start = "right" if rtl else "left"
    meta = data.get("meta", {})
    threshold = float(data.get("settings", {}).get("mastery_threshold", 0.6))
    questions = data["questions"]
    students = data["students"]
    experimental = bool(meta.get("experimental"))
    teacher = (meta.get("teacher") or "").strip()
    credit = L["credit"].format(teacher=teacher) if teacher else ""

    skills = []
    for q in questions:
        if q["skill"] not in skills:
            skills.append(q["skill"])
    skill_qs = {s: [i for i, q in enumerate(questions) if q["skill"] == s]
                for s in skills}
    total_max = sum(q["max"] for q in questions)
    n_st = len(students)
    n_q = len(questions)

    wb = xlsxwriter.Workbook(args[1])
    fmt = {
        "title": wb.add_format({"font_name": "Arial", "font_size": 16, "bold": True,
                                "font_color": NAVY, "align": "center", "valign": "vcenter"}),
        "head": wb.add_format({"font_name": "Arial", "font_size": 11, "bold": True,
                               "bg_color": NAVY, "font_color": "FFFFFF",
                               "align": "center", "valign": "vcenter", "text_wrap": True,
                               "border": 1}),
        "cell": wb.add_format({"font_name": "Arial", "font_size": 11,
                               "align": "center", "valign": "vcenter", "border": 1}),
        "cell_r": wb.add_format({"font_name": "Arial", "font_size": 11,
                                 "align": start, "valign": "vcenter", "border": 1,
                                 "text_wrap": True}),
        "input": wb.add_format({"font_name": "Arial", "font_size": 11,
                                "align": "center", "valign": "vcenter", "border": 1,
                                "bg_color": "FFF2CC", "locked": False}),
        "pct": wb.add_format({"font_name": "Arial", "font_size": 11, "align": "center",
                              "valign": "vcenter", "border": 1, "num_format": "0.0%"}),
        "num": wb.add_format({"font_name": "Arial", "font_size": 11, "align": "center",
                              "valign": "vcenter", "border": 1, "num_format": "0.00"}),
        "credit": wb.add_format({"font_name": "Arial", "font_size": 11, "bold": True,
                                 "font_color": NAVY, "align": "center", "locked": True}),
        "warn": wb.add_format({"font_name": "Arial", "font_size": 12, "bold": True,
                               "font_color": "FFFFFF", "bg_color": RED, "align": "center"}),
        "label": wb.add_format({"font_name": "Arial", "font_size": 11, "bold": True,
                                "bg_color": LIGHT, "align": start, "valign": "vcenter",
                                "border": 1, "text_wrap": True}),
    }

    def new_sheet(name):
        ws = wb.add_worksheet(name)
        if rtl:
            ws.right_to_left()
        ws.set_paper(9)  # A4
        ws.fit_to_pages(1, 0)
        ws.set_margins(left=0.4, right=0.4, top=0.5, bottom=0.5)
        return ws

    def banner(ws, row, last_col):
        if experimental:
            ws.merge_range(row, 0, row, last_col, L["banner"], fmt["warn"])
            ws.set_row(row, 22)
            return row + 1
        return row

    # ---------- الإعدادات ----------
    ws = new_sheet(L["sheets"][0])
    ws.set_column(0, 0, 28)
    ws.set_column(1, 1, 42)
    r = banner(ws, 0, 1)
    ws.merge_range(r, 0, r, 1, L["settings_title"], fmt["title"])
    ws.set_row(r, 30)
    r += 1
    rows = [
        (L["subject"], meta.get("subject", "")),
        (L["grade"], meta.get("grade", "")),
        (L["class"], meta.get("class", "")),
        (L["exam_title"], meta.get("exam_title", "")),
        (L["teacher"], teacher),
        (L["n_questions"], n_q),
        (L["total_marks"], total_max),
        (L["n_students"], n_st),
    ]
    for label, val in rows:
        ws.write(r, 0, label, fmt["label"])
        ws.write(r, 1, val, fmt["cell_r"])
        ws.set_row(r, wrap_height(str(val), 42))
        r += 1
    ws.write(r, 0, L["threshold"], fmt["label"])
    thresh_cell = f"B{r + 1}"
    thresh_row = r
    ws.write_number(r, 1, threshold,
                    wb.add_format({"font_name": "Arial", "font_size": 11, "bold": True,
                                   "align": "center", "border": 1, "num_format": "0%",
                                   "bg_color": "FFF2CC", "locked": False}))
    # Reject typing 90 for 90% (that is 9000%); paste-bypass is caught by the
    # formula guard below + TH_OK checks in every threshold-dependent formula.
    ws.data_validation(thresh_row, 1, thresh_row, 1, {
        "validate": "decimal", "criteria": "between",
        "minimum": 0, "maximum": 1,
        "ignore_blank": False, "show_error": True, "error_type": "stop",
        "error_title": L["threshold"],
        "error_message": L["invalid_threshold"],
        "show_input": True,
        "input_title": L["threshold"],
        "input_message": L["invalid_threshold"],
    })
    ws.conditional_format(thresh_row, 1, thresh_row, 1, {
        "type": "formula",
        "criteria": (f'=IF(NOT(ISNUMBER({thresh_cell})),TRUE,'
                     f'OR({thresh_cell}<0,{thresh_cell}>1))'),
        "format": wb.add_format({"font_name": "Arial", "font_size": 11, "bold": True,
                                 "bg_color": RED, "font_color": "FFFFFF",
                                 "align": "center", "border": 1}),
    })
    r += 1
    # Live warning row (also covers paste-bypass and error-valued threshold)
    ws.merge_range(r, 0, r, 1, "", fmt["warn"])
    ws.write_formula(
        r, 0,
        f'=IF(NOT(ISNUMBER({thresh_cell})),"{L["invalid_threshold"]}",'
        f'IF(OR({thresh_cell}<0,{thresh_cell}>1),"{L["invalid_threshold"]}",""))',
        fmt["warn"], "")
    ws.set_row(r, 24)
    r += 1
    ws.write(r, 0, L["note_label"], fmt["label"])
    note = L["note"]
    ws.write(r, 1, note, fmt["cell_r"])
    ws.set_row(r, wrap_height(note, 42))
    r += 2
    if credit:
        ws.merge_range(r, 0, r, 1, credit, fmt["credit"])
    ws.protect(options={"select_locked_cells": True, "select_unlocked_cells": True})
    TH = f"'{L['sheets'][0]}'!${thresh_cell[0]}${thresh_cell[1:]}"
    # Threshold-validity guard for formulas. Nested IF so an error-valued
    # threshold cell never propagates: ISNUMBER is checked before any
    # comparison touches the cell.
    TH_OK = f"(IF(NOT(ISNUMBER({TH})),FALSE,AND({TH}>=0,{TH}<=1)))"

    # ---------- إدخال الدرجات ----------
    ws = new_sheet(L["sheets"][1])
    ws.set_landscape()
    first_q_col = 1
    last_q_col = first_q_col + n_q - 1
    total_col = last_q_col + 1
    pct_col = total_col + 1
    rec_col = pct_col + 1
    status_col = rec_col + 1
    helper_first = status_col + 1
    helper_last = helper_first + n_q - 1
    ws.set_column(0, 0, 26)
    ws.set_column(first_q_col, last_q_col, 9)
    ws.set_column(total_col, status_col, 14)
    ws.set_column(helper_first, helper_last, None, None, {"hidden": True})
    r = banner(ws, 0, status_col)
    ws.merge_range(r, 0, r, status_col,
                   L["entry_title"].format(exam=meta.get("exam_title", "")), fmt["title"])
    ws.set_row(r, 28)
    r += 1
    hdr = r
    ws.write(hdr, 0, L["student"], fmt["head"])
    for i, q in enumerate(questions):
        ws.write(hdr, first_q_col + i, f"{q['id']}\n({q['max']})", fmt["head"])
    ws.write(hdr, total_col, L["total"], fmt["head"])
    ws.write(hdr, pct_col, L["percent"], fmt["head"])
    ws.write(hdr, rec_col, L["recorded"], fmt["head"])
    ws.write(hdr, status_col, L["input_status"], fmt["head"])
    ws.set_row(hdr, 32)
    ws.freeze_panes(hdr + 1, 1)
    first_data = hdr + 1
    invalid_fmt = wb.add_format({"font_name": "Arial", "font_size": 11, "bold": True,
                                 "bg_color": RED, "font_color": "FFFFFF",
                                 "align": "center", "valign": "vcenter", "border": 1})
    for si, st in enumerate(students):
        row = first_data + si
        ws.write(row, 0, st["name"], fmt["cell_r"])
        for qi in range(n_q):
            v = st["scores"][qi] if qi < len(st["scores"]) else None
            if is_recorded(v):
                ws.write_number(row, first_q_col + qi, float(v), fmt["input"])
            elif v == "-":
                ws.write_string(row, first_q_col + qi, "-", fmt["input"])
            else:
                ws.write_blank(row, first_q_col + qi, None, fmt["input"])
            raw = f"{col_letter(first_q_col+qi)}{row+1}"
            mx = questions[qi]["max"]
            # ISERROR first: an error-valued grade (#N/A etc. from paste or a
            # formula) becomes INVALID instead of propagating into analysis.
            ws.write_formula(
                row, helper_first + qi,
                f'=IF(ISERROR({raw}),"INVALID",'
                f'IF(OR({raw}="",{raw}="-"),"",'
                f'IF(AND(ISNUMBER({raw}),{raw}>=0,{raw}<={mx}),{raw},"INVALID")))',
                fmt["cell"], (float(v) if is_recorded(v) else ""))
        ha, hb = col_letter(helper_first), col_letter(helper_last)
        hrange = f"{ha}{row+1}:{hb}{row+1}"
        rec = [float(v) for v in st["scores"][:n_q] if is_recorded(v)]
        tot = sum(rec)
        complete = len(rec) == n_q
        ws.write_formula(row, total_col,
                         f'=IF(COUNTIF({hrange},"INVALID")>0,"{L["invalid"]}",SUM({hrange}))',
                         fmt["cell"], tot)
        ws.write_formula(row, pct_col,
                         f'=IF(COUNTIF({hrange},"INVALID")>0,"{L["invalid"]}",'
                         f'IF(COUNT({hrange})<{n_q},"{L["incomplete"]}",'
                         f'{col_letter(total_col)}{row+1}/{total_max}))',
                         fmt["pct"], (tot/total_max if complete else L["incomplete"]))
        ws.write_formula(row, rec_col,
                         f'=COUNT({hrange})&"/"&{n_q}',
                         fmt["cell"], f"{len(rec)}/{n_q}")
        ws.write_formula(row, status_col,
                         f'=IF(COUNTIF({hrange},"INVALID")>0,"{L["invalid"]}",'
                         f'IF(COUNT({hrange})<{n_q},"{L["incomplete"]}","{L["complete"]}"))',
                         fmt["cell"], (L["complete"] if complete else L["incomplete"]))
    last_data = first_data + n_st - 1
    # Data validation (blank/'-' allowed) + conditional flag if paste bypasses it
    for qi, q in enumerate(questions):
        c = col_letter(first_q_col + qi)
        top = f"{c}{first_data+1}"
        ws.data_validation(first_data, first_q_col + qi, last_data, first_q_col + qi, {
            "validate": "custom",
            "value": f'=IF(ISERROR({top}),FALSE,OR({top}="",{top}="-",AND(ISNUMBER({top}),{top}>=0,{top}<={q["max"]})))',
            "ignore_blank": True,
            "show_error": True,
            "error_type": "stop",
            "error_title": L["invalid"],
            "error_message": f'0..{q["max"]}',
        })
        ws.conditional_format(first_data, first_q_col + qi, last_data, first_q_col + qi, {
            "type": "formula",
            "criteria": f'=IF(ISERROR({top}),TRUE,AND({top}<>"",{top}<>"-",OR(NOT(ISNUMBER({top})),{top}<0,{top}>{q["max"]})))',
            "format": invalid_fmt,
        })
    r = last_data + 2
    if credit:
        ws.merge_range(r, 0, r, status_col, credit, fmt["credit"])
    ws.protect(options={"select_locked_cells": True, "select_unlocked_cells": True})
    IN = f"'{L['sheets'][1]}'"

    def q_range(qi):
        c = col_letter(helper_first + qi)
        return f"{IN}!{c}{first_data+1}:{c}{last_data+1}"

    # ---------- تحليل الأسئلة ----------
    ws = new_sheet(L["sheets"][2])
    ws.set_landscape()
    widths = [8, 44, 24, 12, 14, 10, 14, 16, 16, 30]
    for i, w in enumerate(widths):
        ws.set_column(i, i, w)
    r = banner(ws, 0, 9)
    ws.merge_range(r, 0, r, 9, L["q_title"], fmt["title"])
    ws.set_row(r, 28)
    r += 1
    heads = L["q_heads"]
    for i, h in enumerate(heads):
        ws.write(r, i, h, fmt["head"])
    ws.set_row(r, 36)
    ws.freeze_panes(r + 1, 0)
    r += 1
    q_first = r
    for qi, q in enumerate(questions):
        rng = q_range(qi)
        ws.write(r, 0, q["id"], fmt["cell"])
        ws.write(r, 1, q.get("text", ""), fmt["cell_r"])
        ws.write(r, 2, q["skill"], fmt["cell_r"])
        ws.write(r, 3, q.get("bloom", ""), fmt["cell"])
        ws.write(r, 4, q.get("difficulty", ""), fmt["cell"])
        ws.write_number(r, 5, q["max"], fmt["cell"])
        vals = [float(st["scores"][qi]) for st in students
                if qi < len(st["scores"]) and is_recorded(st["scores"][qi])]
        avg = sum(vals)/len(vals) if vals else ""
        idx = avg/q["max"] if vals else ""
        lbl = "" if not vals else (L["easy"] if idx>=0.8 else L["medium"] if idx>=0.5 else L["hard"])
        ws.write_formula(r, 6, f"=IF(COUNT({rng})=0,\"\",AVERAGE({rng}))", fmt["num"], avg)
        ws.write_formula(r, 7, f"=IF(COUNT({rng})=0,\"\",AVERAGE({rng})/{q['max']})", fmt["pct"], idx)
        ws.write_formula(r, 8,
                         f"=IF(H{r+1}=\"\",\"\",IF(H{r+1}>=0.8,\"{L['easy']}\",IF(H{r+1}>=0.5,\"{L['medium']}\",\"{L['hard']}\")))",
                         fmt["cell"], lbl)
        ws.write(r, 9, q.get("note", ""), fmt["cell_r"])
        ws.set_row(r, max(wrap_height(q.get("text", ""), 44),
                          wrap_height(q.get("note", ""), 30), 30))
        r += 1
    q_last = r - 1
    ws.conditional_format(q_first, 7, q_last, 7,
                          {"type": "cell", "criteria": "<", "value": 0.5,
                           "format": wb.add_format({"bg_color": "FCE4E4", "font_color": RED})})

    # ---------- مهارات الطلاب (helper matrix) ----------
    ws = new_sheet(L["sheets"][3])
    ws.set_landscape()
    ws.set_column(0, 0, 26)
    ws.set_column(1, len(skills), 16)
    r = banner(ws, 0, len(skills))
    ws.merge_range(r, 0, r, len(skills), L["ms_title"], fmt["title"])
    ws.set_row(r, 28)
    r += 1
    ws.write(r, 0, L["student"], fmt["head"])
    for i, s in enumerate(skills):
        ws.write(r, 1 + i, s, fmt["head"])
    ws.set_row(r, 40)
    ws.freeze_panes(r + 1, 1)
    r += 1
    ms_first = r
    for si, st in enumerate(students):
        ws.write(r, 0, st["name"], fmt["cell_r"])
        in_row = first_data + si + 1
        for i, s in enumerate(skills):
            num = "SUM(" + ",".join(f"{IN}!{col_letter(helper_first+qi)}{in_row}"
                                    for qi in skill_qs[s]) + ")"
            den = "+".join(
                f"(IF(ISNUMBER({IN}!{col_letter(helper_first+qi)}{in_row}),{questions[qi]['max']},0))"
                for qi in skill_qs[s])
            got = sum(float(st["scores"][qi]) for qi in skill_qs[s]
                      if qi < len(st["scores"]) and is_recorded(st["scores"][qi]))
            mx = sum(questions[qi]["max"] for qi in skill_qs[s]
                     if qi < len(st["scores"]) and is_recorded(st["scores"][qi]))
            ws.write_formula(r, 1 + i,
                             f"=IF(({den})=0,\"\",({num})/({den}))", fmt["pct"],
                             (got/mx if mx else ""))
        r += 1
    ms_last = r - 1
    ws.conditional_format(ms_first, 1, ms_last, len(skills),
                          {"type": "formula",
                           "criteria": f"=IF(NOT{TH_OK},FALSE,AND(ISNUMBER(B{ms_first+1}),B{ms_first+1}<{TH}))",
                           "format": wb.add_format({"bg_color": "FCE4E4", "font_color": RED})})
    MS = f"'{L['sheets'][3]}'"

    # python-side stats for cached formula values
    py_skill = {}
    for sname in skills:
        got = mx = below = 0
        for st in students:
            sg = sm = 0
            for qi in skill_qs[sname]:
                if qi < len(st["scores"]) and is_recorded(st["scores"][qi]):
                    got += float(st["scores"][qi]); mx += questions[qi]["max"]
                    sg += float(st["scores"][qi]); sm += questions[qi]["max"]
            if sm and sg/sm < threshold:
                below += 1
        mastery = got/mx if mx else None
        py_skill[sname] = (mastery, below, (1-mastery)*below if mastery is not None else None)
    py_rank = {sname: 1+sum(1 for v in py_skill.values()
                             if v[2] is not None and py_skill[sname][2] is not None and v[2] > py_skill[sname][2])
               for sname in skills}

    # ---------- تحليل المهارات ----------
    ws = new_sheet(L["sheets"][4])
    ws.set_landscape()
    widths = [30, 12, 16, 18, 16, 14, 34]
    for i, w in enumerate(widths):
        ws.set_column(i, i, w)
    r = banner(ws, 0, 6)
    ws.merge_range(r, 0, r, 6, L["sk_title"],
                   fmt["title"])
    ws.set_row(r, 28)
    r += 1
    heads = L["sk_heads"]
    for i, h in enumerate(heads):
        ws.write(r, i, h, fmt["head"])
    ws.set_row(r, 40)
    r += 1
    sk_first = r
    for i, s in enumerate(skills):
        num = "+".join(f"SUM({q_range(qi)})" for qi in skill_qs[s])
        den = "+".join(f"COUNT({q_range(qi)})*{questions[qi]['max']}"
                       for qi in skill_qs[s])
        ms_col = col_letter(1 + i)
        ws.write(r, 0, s, fmt["cell_r"])
        ws.write_number(r, 1, len(skill_qs[s]), fmt["cell"])
        _m, _b, _p = py_skill[s]
        ws.write_formula(r, 2, f"=IF(({den})=0,\"\",({num})/({den}))", fmt["pct"],
                         (_m if _m is not None else ""))
        ws.write_formula(r, 3,
                         f"=IF(NOT{TH_OK},\"\",COUNTIF({MS}!{ms_col}{ms_first+1}:{ms_col}{ms_last+1},\"<\"&{TH}))",
                         fmt["cell"], _b)
        ws.write_formula(r, 4, f"=IF(OR(C{r+1}=\"\",D{r+1}=\"\"),\"\",(1-C{r+1})*D{r+1})", fmt["num"],
                         (_p if _p is not None else ""))
        r += 1
    sk_last = r - 1
    for row in range(sk_first, sk_last + 1):
        sname = skills[row - sk_first]
        _m = py_skill[sname][0]
        ws.write_formula(row, 5,
                         f"=IF(E{row+1}=\"\",\"\",RANK(E{row+1},E{sk_first+1}:E{sk_last+1}))",
                         fmt["cell"], (py_rank[sname] if _m is not None else ""))
        ws.write_formula(row, 6,
                         f"=IF(NOT{TH_OK},\"{L['invalid_threshold']}\","
                         f"IF(C{row+1}=\"\",\"{L['insufficient']} — {L['no_scores']}\","
                         f"IF(C{row+1}>={TH},\"{L['mastered']}\",\"{L['missing']}\")))",
                         fmt["cell_r"],
                         (f"{L['insufficient']} — {L['no_scores']}" if _m is None else
                          L["mastered"] if _m >= threshold else L["missing"]))
        ws.set_row(row, 30)
    ws.conditional_format(sk_first, 2, sk_last, 2,
                          {"type": "formula",
                           "criteria": f"=IF(NOT{TH_OK},FALSE,AND(ISNUMBER(C{sk_first+1}),C{sk_first+1}<{TH}))",
                           "format": wb.add_format({"bg_color": "FCE4E4", "font_color": RED,
                                                    "bold": True})})
    # Hidden helpers for the live remediation plan: H = weak priority key,
    # I = unique rank among weak skills (ties keep sheet order).
    ws.set_column(7, 8, None, None, {"hidden": True})
    weak_sorted = sorted([x for x in skills
                          if py_skill[x][0] is not None and py_skill[x][0] < threshold],
                         key=lambda x: -py_skill[x][2])
    weak_rank = {name: i + 1 for i, name in enumerate(weak_sorted)}
    for row in range(sk_first, sk_last + 1):
        sname = skills[row - sk_first]
        _m, _b, _p = py_skill[sname]
        is_weak = _m is not None and _m < threshold
        ws.write_formula(row, 7,
                         f'=IF(NOT{TH_OK},"",IF(OR(C{row+1}="",C{row+1}>={TH}),"",E{row+1}))',
                         fmt["num"], (_p if is_weak else ""))
        ws.write_formula(row, 8,
                         f'=IF(H{row+1}="","",COUNTIF($H${sk_first+1}:$H${sk_last+1},">"&H{row+1})'
                         f'+COUNTIF($H${sk_first+1}:H{row+1},H{row+1}))',
                         fmt["cell"], (weak_rank.get(sname, "")))
    SK = f"'{L['sheets'][4]}'"
    # Column chart: ar = value axis RIGHT + categories reversed;
    # en = value axis LEFT + normal category order
    chart = wb.add_chart({"type": "column"})
    chart.add_series({
        "name": L["chart_series"],
        "categories": [L["sheets"][4], sk_first, 0, sk_last, 0],
        "values": [L["sheets"][4], sk_first, 2, sk_last, 2],
        "fill": {"color": TEAL},
        "data_labels": {"percentage": False, "num_format": "0%"},
    })
    chart.set_title({"name": L["chart_title"], "name_font": {"name": "Arial", "size": 13}})
    chart.set_x_axis({"reverse": rtl, "position": "bottom",
                      "num_font": {"name": "Arial", "size": 10}})
    chart.set_y_axis({"position": "right" if rtl else "left", "min": 0, "max": 1, "num_format": "0%",
                      "num_font": {"name": "Arial", "size": 10},
                      "major_gridlines": {"visible": True}})
    chart.set_legend({"none": True})
    chart.set_size({"width": 980, "height": 460})
    ws.insert_chart(sk_last + 2, 0, chart)

    # ---------- الطلاب ----------
    ws = new_sheet(L["sheets"][5])
    ws.set_column(0, 0, 26)
    for i, w in enumerate([14, 14, 16, 18, 34], start=1):
        ws.set_column(i, i, w)
    r = banner(ws, 0, 5)
    ws.merge_range(r, 0, r, 5, L["st_title"], fmt["title"])
    ws.set_row(r, 28)
    r += 1
    for i, h in enumerate(L["st_heads"]):
        ws.write(r, i, h, fmt["head"])
    ws.set_row(r, 32)
    ws.freeze_panes(r + 1, 0)
    r += 1
    st_first = r
    ms_hdr = ms_first - 1
    for si, st in enumerate(students):
        in_row = first_data + si + 1
        ws.write(r, 0, st["name"], fmt["cell_r"])
        rec = [float(v) for v in st["scores"][:n_q] if is_recorded(v)]
        tot = sum(rec)
        complete = len(rec) == n_q
        pctv = tot/total_max if complete else L["incomplete"]
        ws.write_formula(r, 1, f"={IN}!{col_letter(total_col)}{in_row}", fmt["cell"], tot)
        ws.write_formula(r, 2, f"={IN}!{col_letter(pct_col)}{in_row}", fmt["pct"], pctv)
        ws.write_formula(r, 3, f"={IN}!{col_letter(rec_col)}{in_row}", fmt["cell"],
                         f"{len(rec)}/{n_q}")
        ws.write_formula(r, 4,
                         f'=IF({IN}!{col_letter(status_col)}{in_row}="{L["invalid"]}","{L["invalid"]}",'
                         f'IF({IN}!{col_letter(status_col)}{in_row}="{L["incomplete"]}","{L["incomplete"]}",'
                         f'IF(NOT{TH_OK},"{L["invalid_threshold"]}",'
                         f'IF(C{r+1}>={TH},"{L["student_mastered"]}","{L["needs_follow"]}"))))',
                         fmt["cell"],
                         (L["incomplete"] if not complete else
                          L["student_mastered"] if pctv >= threshold else L["needs_follow"]))
        # weakest skill: live formula over the Student Skills matrix
        ms_row = ms_first + si + 1
        ms_range = f"{MS}!B{ms_row}:{col_letter(len(skills))}{ms_row}"
        weak, weak_pct = "", None
        for sname in skills:
            got = [st["scores"][qi] for qi in skill_qs[sname]
                   if qi < len(st["scores"]) and is_recorded(st["scores"][qi])]
            mx = sum(questions[qi]["max"] for qi in skill_qs[sname]
                     if qi < len(st["scores"]) and is_recorded(st["scores"][qi]))
            if mx:
                p = sum(float(x) for x in got) / mx
                if weak_pct is None or p < weak_pct:
                    weak, weak_pct = sname, p
        ws.write_formula(
            r, 5,
            f'=IF(COUNT({ms_range})=0,"{L["insufficient"]}",'
            f'INDEX({MS}!$B${ms_hdr+1}:${col_letter(len(skills))}${ms_hdr+1},'
            f'MATCH(MIN({ms_range}),{ms_range},0))&" ("&TEXT(MIN({ms_range}),"0%")&")")',
            fmt["cell_r"],
            (f"{weak} ({weak_pct:.0%})" if weak else L["insufficient"]))
        ws.set_row(r, 24)
        r += 1
    st_last = r - 1
    ws.conditional_format(st_first, 2, st_last, 2,
                          {"type": "formula",
                           "criteria": f"=IF(NOT{TH_OK},FALSE,AND(ISNUMBER(C{st_first+1}),C{st_first+1}<{TH}))",
                           "format": wb.add_format({"bg_color": "FCE4E4", "font_color": RED})})

    # ---------- خطة علاجية (live formulas) ----------
    skill_stats = []
    for sname in skills:
        mastery, below, priority = py_skill[sname]
        skill_stats.append((sname, mastery, below, priority or 0))
    weak_skills = sorted([x for x in skill_stats
                          if x[1] is not None and x[1] < threshold],
                         key=lambda x: -x[3])
    any_data = any(x[1] is not None for x in skill_stats)
    all_data = all(x[1] is not None for x in skill_stats)
    if not any_data:
        summary_cached = L["insufficient"]
    elif not weak_skills:
        summary_cached = L["no_weak"] if all_data else L["no_weak_some"]
    else:
        w = weak_skills[0]
        summary_cached = f"{L['weakest']}{w[0]} ({w[1]:.1%})"

    ws = new_sheet(L["sheets"][6])
    ws.set_landscape()
    for i, w in enumerate([8, 30, 14, 52, 30], start=0):
        ws.set_column(i, i, w)
    r = banner(ws, 0, 4)
    ws.merge_range(r, 0, r, 4, L["plan_title"], fmt["title"])
    ws.set_row(r, 28)
    r += 1
    sk_c = f"{SK}!$C${sk_first+1}:$C${sk_last+1}"
    sk_i = f"{SK}!$I${sk_first+1}:$I${sk_last+1}"
    sk_a = f"{SK}!$A${sk_first+1}:$A${sk_last+1}"
    sk_d = f"{SK}!$D${sk_first+1}:$D${sk_last+1}"
    ws.merge_range(r, 0, r, 4, "", fmt["cell_r"])
    ws.write_formula(
        r, 0,
        f'=IF(NOT{TH_OK},"{L["invalid_threshold"]}",'
        f'IF(COUNT({sk_c})=0,"{L["insufficient"]}",'
        f'IF(COUNT({sk_i})=0,IF(COUNT({sk_c})<{len(skills)},"{L["no_weak_some"]}","{L["no_weak"]}"),'
        f'"{L["weakest"]}"&INDEX({sk_a},MATCH(1,{sk_i},0))&" ("&'
        f'TEXT(INDEX({sk_c},MATCH(1,{sk_i},0)),"0.0%")&")")))',
        fmt["cell_r"], summary_cached)
    ws.set_row(r, 30)
    r += 1
    for i, h in enumerate(L["plan_heads"]):
        ws.write(r, i, h, fmt["head"])
    ws.set_row(r, 36)
    r += 1
    plan_first = r
    for k in range(1, len(skills) + 1):
        cached = weak_skills[k - 1] if k <= len(weak_skills) else None
        action_cached = (L["action_pre"] + cached[0] + L["action_mid"]
                         + str(cached[2]) + L["action_post"]) if cached else ""
        ws.write_formula(r, 0, f'=IF({k}>COUNT({sk_i}),"",{k})', fmt["cell"],
                         (k if cached else ""))
        ws.write_formula(r, 1,
                         f'=IF($A{r+1}="","",INDEX({sk_a},MATCH($A{r+1},{sk_i},0)))',
                         fmt["cell_r"], (cached[0] if cached else ""))
        ws.write_formula(r, 2,
                         f'=IF($A{r+1}="","",INDEX({sk_c},MATCH($A{r+1},{sk_i},0)))',
                         fmt["pct"], (cached[1] if cached else ""))
        ws.write_formula(r, 3,
                         f'=IF($A{r+1}="","","{L["action_pre"].replace(chr(34), chr(34)*2)}"&$B{r+1}&"{L["action_mid"].replace(chr(34), chr(34)*2)}"&'
                         f'INDEX({sk_d},MATCH($A{r+1},{sk_i},0))&"{L["action_post"].replace(chr(34), chr(34)*2)}")',
                         fmt["cell_r"], action_cached)
        ws.write_formula(r, 4,
                         f'=IF($A{r+1}="","", "{L["check"]}")'.replace('", "', '","'),
                         fmt["cell_r"], (L["check"] if cached else ""))
        ws.set_row(r, 45)
        r += 1

    wb.close()
    print(f"OK {args[1]} lang={lang} students={n_st} questions={n_q} skills={len(skills)} "
          f"weak={len(weak_skills)} experimental={experimental}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
