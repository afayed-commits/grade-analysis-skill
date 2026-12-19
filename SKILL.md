---
name: grade-analysis
description: >
  تحليل درجات الاختبارات للمعلم: تحديد مهارة كل سؤال ومستوى صعوبته ومستوى
  بلوم، اكتشاف المهارات المفقودة عند الطلاب، ترتيب المهارات الأكثر احتياجًا
  للعلاج، وخطة علاجية — في ملف Excel سليم بلغتك (عربي RTL بمحور رأسي على
  اليمين، أو إنجليزي LTR بمحور على اليسار، احتواء النص، بلا أخطاء).
  Teacher grade analysis: map each exam question to its skill, Bloom level
  and difficulty, find missing/weak skills, rank remediation priorities, and
  build a correct Excel workbook in the teacher's language — Arabic RTL
  (value axis on the right) or English LTR (value axis on the left). Use for تحليل الدرجات، تحليل نتائج الاختبار، المهارات المفقودة،
  مستوى صعوبة الأسئلة، خطة علاجية، grade analysis, item analysis,
  skills gap, remediation plan.
---

# Grade Analysis — تحليل الدرجات والمهارات

Help a teacher turn exam scores into decisions: which skills are missing,
which questions were actually hard, which students need follow-up, and what
to remediate first — delivered as a correct Excel workbook in the
teacher's own language.

## Language (bilingual: Arabic / English)

- **Match the teacher's language.** If the teacher asks in English (an
  English teacher, an American teacher, any English request), reply in
  English and build the workbook in **English LTR**. If they ask in Arabic,
  reply in Arabic and build **Arabic RTL**. An explicit language choice
  always wins over the request language.
- Pass it to the builder: `meta.language: "ar" | "en"` in the input JSON
  (or `--lang ar|en`). If omitted, the script auto-detects from the input
  text, but always set it explicitly from the conversation.
- English mode: LTR sheets named Settings / Grade Entry / Question
  Analysis / Student Skills / Skill Analysis / Students / Remediation
  Plan, English headers and status text, chart value axis on the LEFT,
  categories in normal order, credit "Designed by {teacher}", experimental
  banner "Experimental data — not official results".
- Arabic mode is unchanged: RTL, Arabic sheet names, value axis on the
  RIGHT, categories reversed, credit «تصميم الأستاذ/ {teacher}».
- Question text, skill names, Bloom/difficulty labels and student names
  come from the input — write them in the teacher's language (e.g.
  Remember/Understand/Apply and Easy/Medium/Hard in English mode).

Reply plainly and simply, one small step at a time.

## Hard rules (never break)

- **Never enter national IDs** (أرقام الهوية) in any file. Names and scores only.
- **Blank or `-` grade = unrecorded, not zero.** Exclude it from every
  average and denominator; never silently convert it to 0. Fractional
  grades within range are accepted; non-numeric, negative or above-max
  scores are rejected in JSON and flagged invalid in the sheet (data
  validation + conditional formatting), never producing a misleading
  percent or `#VALUE!`. Error-valued grade cells (`#N/A`, `#VALUE!`,
  `#DIV/0!` from paste/formulas) are flagged invalid the same way and
  never propagate into analysis.
- **Incomplete students show «غير مكتمل» / "Incomplete"**, not a final
  percent, in Grade Entry and Students, with the recorded-questions
  count (e.g. 7/10). Recording the rest as 0 makes it complete.
- **The Remediation Plan and weakest-skill summary are live formulas**:
  editing grades or the mastery threshold in the workbook updates them
  without rerunning Python. A skill with no recorded grades is
  «البيانات غير كافية» / "Insufficient data" — neither mastered nor weak —
  which is distinct from "no skills below the threshold".
- **Per-skill analysis requires per-question scores.** If only totals exist,
  randomly distributing a total across skills is ONLY a labelled
  «بيانات تجريبية — ليست نتائج رسمية» model. Say so plainly, stamp the
  workbook (script flag `experimental: true`), and never present it as
  official per-skill results.
- **Mastery threshold** (حد الإتقان) defaults to **60%**, lives in the
  settings sheet («الإعدادات» / Settings), and every status formula references it — never bury
  the number inside formulas. It must be a percentage 0%–100%: typing
  `90` instead of `90%` (9000%) is rejected by data validation, and if
  pasted past it, analysis/plan show «حد الإتقان غير صالح» / "Invalid
  mastery threshold" instead of a misleading plan. In JSON use a
  fraction (`0.9` = 90%); `90` is rejected with a clear error.
- **Designer credit is configurable**: «تصميم الأستاذ/ {teacher name}»
  (Arabic) / "Designed by {teacher name}" (English) on the settings and
  grade-entry sheets, in locked cells with sheet protection on; input
  cells stay unlocked. Blank teacher name = no credit line.
- Any questions you generate: distribute correct-answer positions across
  the choices; keep the answer key separate from the student sheet.

## Excel rules (both languages, Excel 2021-safe)

- Build with **XlsxWriter**. openpyxl-written files trigger Excel 2021's
  repair prompt; openpyxl is for reading/auditing only.
- Write data in logical order (first column = A). Arabic mode sets
  `ws.right_to_left()` on EVERY sheet and the flag mirrors it — never
  reverse columns by hand. English mode sets no RTL flag (plain LTR).
- **Charts follow the language**: Arabic — column chart value axis on the
  RIGHT (`position: right`), categories reversed (`reverse: True`, first
  category at the right); assert category axis `axPos="b"`,
  `crosses="autoZero"`, `orientation="maxMin"`, value axis `axPos="r"`.
  English — value axis on the LEFT (`position: left`, `axPos="l"`),
  categories in normal order (no `maxMin`).
- **Text fit**: every wrap-text cell gets an explicit row height fitting
  its full text (~15pt per wrapped line at 11pt). No half-clipped lines.
- Western digits (0-9) stay western. Percents stored as fractions with
  `0.0%` format. Sheet names quoted in formulas in both languages:
  `'تحليل المهارات'!B5`, `'Skill Analysis'!B5`.
- Pre-2007 formulas only (`SUM`, `AVERAGE`, `COUNTIF`, `RANK`, `IF`).
  Scan workbook XML before delivery for `_xlfn`, modern functions
  (`XLOOKUP`, `FILTER`, `TEXTJOIN`, `ENCODEURL`…), `#REF!`, `#NAME?`.
- Formulas carry correct cached values (pass `value=` to `write_formula`)
  so previews and chart data are right before Excel recalculates.

## Workflow

### 1. Inputs
Collect: the exam (photos / PDF / text), the grades file (**per-question
scores preferred**; totals-only → experimental-data warning above),
subject, grade, class, teacher name, mastery threshold if not 60%, and the
**workbook language** (default: the language the teacher asked in).
If per-question scores are missing, ask for them before building anything
official.

### 2. Map questions → skills (teacher approves first)
Extract every question. For each: the skill (المهارة, one clear skill),
Bloom level (تذكر/فهم/تطبيق/تحليل/تقويم/إبداع — Remember/Understand/
Apply/Analyze/Evaluate/Create), expected difficulty (سهل/متوسط/صعب —
Easy/Medium/Hard) with a one-line justification, and the question's max
score. Write all of these in the teacher's language.
**Show the mapping table to the teacher and wait for approval** before
building the workbook. Merge near-duplicate skills; 3–8 skills per exam
is the useful range.

### 3. Compute
- Per question: مؤشر الصعوبة = متوسط الدرجة ÷ الدرجة الكلية للسؤال
  (نسبة الإجابة الصحيحة). Actual difficulty: ≥80% سهل, 50–79% متوسط,
  <50% صعب. Flag questions whose actual difficulty contradicts the
  expected one — they usually signal a teaching gap or a flawed item.
- Per skill: إتقان الفصل = مجموع درجات أسئلة المهارة ÷ مجموع الدرجات
  الكلية المسجلة لها. المهارات المفقودة = إتقانها دون حد الإتقان.
- Remediation priority = (1 − إتقان الفصل) × عدد الطلاب دون الحد.
  Rank skills by it: a skill many students miss outranks a slightly
  weaker skill few students miss.
- Per student: total, percent, status (متقن / يحتاج متابعة), weakest
  skill. Students below threshold = قائمة المتابعة.

### 4. Build the workbook
Use `scripts/build_analysis.py input.json output.xlsx [--lang ar|en]`
(JSON shape is in its docstring; see `examples/` in the repo — Arabic and
English samples). Set `meta.language` from the teacher's language. Sheets
produced (Arabic / English): «الإعدادات»/Settings (threshold + credit,
protected), «إدخال الدرجات»/Grade Entry (yellow unlocked inputs, totals,
protected), «تحليل الأسئلة»/Question Analysis, «مهارات الطلاب»/Student
Skills (student × skill matrix), «تحليل المهارات»/Skill Analysis (mastery,
missing skills, priority rank, column chart — right-axis in Arabic,
left-axis in English), «الطلاب»/Students, «خطة علاجية»/Remediation Plan
(weak skills by priority with concrete actions + re-check step).
Then enrich the remediation plan with subject-specific actions for the
weakest skills — generic text is a starting point, not the deliverable.

### 5. Verify before delivering (mandatory)
Run `scripts/self_check.py output.xlsx --lang ar|en` (direction flags,
chart axis positions for that language, no `_xlfn`/`#REF!`/`#NAME?`,
formulas present). Render every sheet to images (LibreOffice → PDF → PNG)
and LOOK: Arabic — first column on the right, chart axis on the right;
English — first column on the left, chart axis on the left; no clipped
text, percents sane, experimental banner present when required. Spot-check 2–3 computed
values by hand. Deliver the XlsxWriter original, never a
LibreOffice-resaved copy.

### 6. Deliver
Send the .xlsx plus a short summary in the teacher's language: hardest
question, missing skills ranked, how many students need follow-up, and the
first remediation step. State plainly anything skipped or unverified.
