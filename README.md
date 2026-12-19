# تحليل الدرجات — Grade Analysis Skill

مهارة تساعد المعلم على تحليل نتائج الاختبارات: تحديد مهارة كل سؤال ومستوى
صعوبته ومستوى بلوم، اكتشاف **المهارات المفقودة** عند الطلاب، ترتيب
**المهارات الأكثر احتياجًا للعلاج**، وبناء **خطة علاجية** — كل ذلك في ملف
Excel سليم بلغة المعلم: عربي RTL (المحور الرأسي للرسم البياني على اليمين)
أو إنجليزي LTR (المحور على اليسار)، النصوص كاملة الاحتواء، وبلا أخطاء صيغ
في Excel 2021.

## سير العمل

1. **المدخلات**: الاختبار (صور/‏PDF/نص)، ودرجات الطلاب **لكل سؤال على حدة**
   (هذا شرط التحليل الحقيقي للمهارات)، والمادة والصف والفصل واسم المعلم.
2. **ربط الأسئلة بالمهارات**: كل سؤال ← مهارة + مستوى بلوم + صعوبة متوقعة
   مع تبرير قصير، ويعتمد المعلم الجدول قبل البناء.
3. **الحساب**: مؤشر صعوبة كل سؤال (نسبة الإجابة الصحيحة)، إتقان الفصل لكل
   مهارة، المهارات دون حد الإتقان (افتراضيًا 60% وقابل للتعديل)، وأولوية
   العلاج = (1 − الإتقان) × عدد الطلاب دون الحد.
4. **المخرجات**: ملف Excel من 7 أوراق: الإعدادات، إدخال الدرجات، تحليل
   الأسئلة، مهارات الطلاب، تحليل المهارات (مع رسم بياني)، الطلاب، خطة علاجية.
   **اللغة**: تتبع لغة طلب المعلم تلقائيًا (عربي RTL أو إنجليزي LTR بأسماء
   أوراق وعناوين إنجليزية ومحور رسم على اليسار)، ويمكن فرضها بـ
   `meta.language` في ملف الإدخال أو `--lang ar|en`.
5. **التحقق**: فحص ذاتي آلي + معاينة بصرية لكل ورقة قبل التسليم.

## قواعد مهمة

- **لا تُدخل أرقام الهوية الوطنية** في أي ملف.
- الخلية الفارغة أو «-» تعني درجة **غير مسجلة** وليست صفرًا، وتُستبعد من
  بسط ومقام كل تحليل. الطالب الناقص تظهر نسبته «غير مكتمل» مع عدد الأسئلة
  المسجلة (مثل 7/10). الدرجات الكسرية مقبولة، وغير الرقمية أو السالبة أو
  الأعلى من درجة السؤال مرفوضة/مُعلَّمة كغير صالحة، وكذلك خلايا الخطأ
  مثل #N/A. حد الإتقان نسبة بين 0% و100% فقط (90 بدل 90% مرفوضة ويظهر
  تنبيه بدل خطة مضللة؛ في JSON اكتب 0.9). خطة العلاج وملخص أضعف
  مهارة معادلات حية تتحدث بتغيير الدرجات أو حد الإتقان دون إعادة تشغيل.
- ⚠️ **تحذير البيانات التجريبية**: تحليل المهارات الحقيقي يحتاج درجات لكل
  سؤال. إذا توفرت المجاميع فقط، فتوزيع المجموع على المهارات نموذج
  «بيانات تجريبية — ليست نتائج رسمية» ويُختم به الملف، ولا يُقدَّم أبدًا
  كنتيجة رسمية لكل مهارة.

## الاستخدام

```bash
pip install -r requirements.txt
python scripts/build_analysis.py examples/sample-input.json output.xlsx
python scripts/self_check.py output.xlsx
```

صيغة الإدخال JSON موثقة في بداية `scripts/build_analysis.py`. أمثلة كاملة:
عربي `examples/sample-input.json` ← `examples/sample-output.xlsx`،
وإنجليزي `examples/sample-input-en.json` ← `examples/sample-output-en.xlsx`
(بيانات اصطناعية موسومة «بيانات تجريبية» / "Experimental data").

---

# Grade Analysis Skill (English)

A skill that helps a teacher analyze exam results: map each question to its
skill, Bloom level and expected difficulty, find **missing skills** among
students, rank **remediation priorities**, and produce a **remediation
plan** — as a correct Excel workbook **in the teacher's language**: Arabic
RTL (chart value axis on the right) or English LTR (value axis on the
left, English sheet names and headers), full text fit, no formula errors
in Excel 2021.

## Workflow

1. **Inputs**: the exam (photos/PDF/text), **per-question scores** (required
   for real per-skill analysis), subject, grade, class, teacher name.
2. **Question→skill mapping** with Bloom level and expected difficulty,
   approved by the teacher before building.
3. **Computation**: per-question difficulty index, per-skill class mastery,
   skills below the mastery threshold (default 60%, configurable), and
   remediation priority = (1 − mastery) × students below threshold.
4. **Output**: a 7-sheet workbook (Settings, Grade Entry, Question
   Analysis, Student Skills, Skill Analysis with chart, Students,
   Remediation Plan). **Language**: follows the teacher's request language
   automatically (Arabic RTL or English LTR); force it with
   `meta.language` in the input JSON or `--lang ar|en`. If omitted, the
   builder auto-detects from the input text.
5. **Verification**: automated self-check + visual preview of every sheet.

## Important rules

- **Never enter national IDs** in any file.
- Blank or `-` means **unrecorded**, never zero, and is excluded from
  every numerator and denominator. Incomplete students show "Incomplete"
  with the recorded count (e.g. 7/10). Fractional grades are accepted;
  non-numeric, negative or above-max grades are rejected/flagged invalid,
  as are error-valued cells (#N/A etc.). The mastery threshold must be
  0%–100% (90 instead of 90% is rejected/warned, never a misleading plan;
  in JSON use 0.9).
  The Remediation Plan and weakest-skill summary are live formulas that
  update when grades or the mastery threshold change.
- ⚠️ **Experimental-data warning**: real per-skill analysis requires
  per-question scores. With totals only, distributing a total across skills
  is a labelled «بيانات تجريبية» (experimental data) model, stamped on the
  workbook, and must never be presented as official per-skill results.

## Usage

```bash
pip install -r requirements.txt
python scripts/build_analysis.py examples/sample-input-en.json output.xlsx
python scripts/self_check.py output.xlsx --lang en
python tests/run_tests.py   # validates BOTH Arabic RTL and English LTR
```

Full examples: Arabic `examples/sample-input.json` →
`examples/sample-output.xlsx`; English `examples/sample-input-en.json` →
`examples/sample-output-en.xlsx` (synthetic data, stamped experimental).

MIT License — see [LICENSE](LICENSE).
