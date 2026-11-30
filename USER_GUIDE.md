# Excel Data Entry Samples: User Guide

Three practice workbooks and one source PDF. **All names, phone numbers, emails and amounts are made up.** The workbooks are samples, labeled SAMPLE, and use no macros, so they open in Excel and LibreOffice.

| File | What it shows |
|---|---|
| `SAMPLE_Client_Student_Management_System.xlsx` | A school records system: students, marks, attendance, results, class reports, report card by student ID |
| `SAMPLE_Client_PDF_to_Excel_Invoice_Register.xlsx` | A PDF invoice register typed into Excel, checked against the PDF, with a sales summary |
| `SAMPLE_Client_Data_Cleaning_Before_After.xlsx` | A messy customer list cleaned with formulas, with a before and after comparison |
| `SAMPLE_Invoice_Register_Oct2026.pdf` | The source document for the invoice workbook |

**Colors used in all three files:** blue text on a plain cell is something you type. Grey cells are formulas, leave them alone. Yellow cells are settings you can change.

**Protection:** the formula cells are locked so they are not overwritten by accident. There is no password. To unlock a sheet, go to Review, then Unprotect Sheet.

---

## 1. Student Management System

**Tabs**

- **Dashboard**: key numbers (students, pass rate, average score, average attendance, students needing attention, top student), a table per class, averages per subject, grade distribution, top 5 students and three charts. Everything updates by itself.
- **Students**: one row per student. Type the name, class, gender, five marks (0 to 100) and days present. Total, average, grade, attendance %, result and rank are calculated.
- **Student Card**: pick a Student ID from the dropdown to see that student's report card: marks next to the class average, grade, attendance, result and rank.
- **Settings**: pass mark, minimum attendance, days in the term, the grade scale and the class list. Change a value and every sheet follows.

**How results work**

- Pass: average is at or above the pass mark and attendance is at or above the minimum.
- At risk (attendance): average is enough but attendance is below the minimum.
- Fail: average is below the pass mark.
- Marks below the pass mark show in red. Low attendance shows in red text.

**Entering data**

- Class and gender are dropdowns. Marks only accept 0 to 100. Days present cannot be more than the days in the term.
- To add a student, unprotect the Students sheet, copy the last row down, change the ID and the blue cells, and extend the ranges used by the Dashboard if you go past row 28.

**Skills it shows:** VLOOKUP (grade scale), INDEX/MATCH (student card, top 5), COUNTIFS and AVERAGEIFS (class table), RANK, named ranges, data validation, conditional formatting, charts, sheet protection.

---

## 2. PDF to Excel: Invoice Register

**Tabs**

- **Summary**: sales without VAT, VAT, total with VAT, number of invoices, average invoice, and sales by customer, by item and by week, with charts.
- **Invoice_Data**: every line of the PDF, typed as printed (blue columns). Description, region, recalculated amount, difference, checks and total with VAT are formulas.
- **Quality Check**: compares the totals printed on the PDF with what Excel adds up.
- **Lists**: VAT rate, tolerance for the amount check, customer list with regions, price list.

**Quality Check meanings**

- *MATCH*: the Excel total equals the PDF total.
- *PASS*: the check found nothing wrong (no duplicate invoice numbers, no blanks, no numbers stored as text, dates inside October 2026, prices equal to the price list).
- *REVIEW*: something needs a look. In this sample, invoice INV-2610 is printed 90 EGP short in the PDF (the printed amount does not equal quantity times unit price). The line is highlighted yellow on Invoice_Data. The printed amount is kept as typed, and the reports use the recalculated amount. This was left in on purpose to show how a source error is found and documented.

**Adding rows:** unprotect the sheet, type the new invoice under the last row, and copy the formula cells from the row above. Customer and item are dropdowns that read from Lists.

**Skills it shows:** SUMIFS and COUNTIFS, INDEX/MATCH and VLOOKUP, ROUND, control totals, data validation, conditional formatting, charts.

---

## 3. Data Cleaning: Before and After

**Tabs**

- **Summary**: how many rows had each problem, a before and after comparison, four checks and a chart.
- **Raw_Data**: the original list with mixed capitals, extra spaces, seven phone formats, four date formats, amounts typed as text, missing or wrong emails, spelling variants of cities and repeated customers. Keep it unchanged.
- **Clean_Data**: formulas that clean each raw row.
- **Final_Unique**: the clean list with repeats removed, ready to import. A blank phone or email means the original was missing or invalid and needs to be asked from the customer.
- **City_Map**: the table that turns each spelling into one standard city. Add a new spelling here and the clean data follows.

**Cleaning rules**

- Name: remove extra spaces and capitalize each word (TRIM, PROPER).
- Phone: remove spaces, dashes, brackets and the plus sign. Convert +20 and 20 prefixes and a missing leading 0 to the 11-digit form 01xxxxxxxxx. The phone is valid if it has 11 digits and starts with 01.
- Email: lower case, no spaces. Marked Missing if empty and Invalid if it has no @ followed by a dot.
- City: matched against City_Map with VLOOKUP.
- Amount: remove "EGP" and commas, then convert the text to a number.
- Order date: the dates came as text in four formats. They were converted by hand, reading 02/03/2026 as day/month, and not by formula.
- Repeats: the same phone number (or the same name when the phone is invalid) counts as a repeat. The first entry is kept.

**Summary checks:** all four should say PASS: final rows equal the unique rows, raw rows equal unique plus repeats, no unmapped cities, all amounts became numbers.

**Final_Unique** holds pasted values, not formulas. If you change Raw_Data, filter Clean_Data on Duplicate? = Unique and paste the values again.

**Skills it shows:** TRIM, PROPER, LOWER, SUBSTITUTE, LEFT, MID, LEN, VLOOKUP, nested IF, COUNTIF for repeats, conditional formatting, before and after reporting.

---

<div dir="rtl">

# دليل الاستخدام (بالعربي)

ثلاث ملفات إكسل للتدريب وملف PDF واحد. **كل الأسماء والأرقام والإيميلات والمبالغ خيالية.** الملفات نماذج عليها كلمة SAMPLE، ومفيهاش ماكرو، وبتفتح على إكسل وLibreOffice.

**الألوان في الملفات الثلاثة:** الكتابة الزرقاء في خلية عادية يعني بتكتبها بنفسك. الخلايا الرمادية معادلات متلمسهاش. الخلايا الصفراء إعدادات تقدر تغيرها.

**الحماية:** خلايا المعادلات مقفولة عشان متتمسحش بالغلط. مفيش كلمة سر. لفك الحماية: مراجعة (Review) ثم إلغاء حماية الورقة (Unprotect Sheet).

## 1. نظام إدارة الطلاب

- **Dashboard**: أرقام رئيسية (عدد الطلاب، نسبة النجاح، متوسط الدرجات، متوسط الحضور، اللي محتاجين متابعة، الأول) وجدول لكل فصل ومتوسط كل مادة وتوزيع التقديرات وأفضل 5 وثلاث رسومات. كله بيتحدث لوحده.
- **Students**: سطر لكل طالب. اكتب الاسم والفصل والنوع وخمس درجات (من 0 لـ 100) وأيام الحضور. المجموع والمتوسط والتقدير ونسبة الحضور والنتيجة والترتيب بيتحسبوا لوحدهم.
- **Student Card**: اختار رقم الطالب من القائمة وهتشوف شهادته: درجاته جنب متوسط الفصل والتقدير والحضور والنتيجة والترتيب.
- **Settings**: درجة النجاح وأقل نسبة حضور وعدد أيام الفصل الدراسي ومقياس التقديرات وقائمة الفصول. غيّر قيمة وكل الورق يتغير.

**إزاي النتيجة بتتحسب**

- ناجح (Pass): المتوسط على درجة النجاح أو أعلى، والحضور على الحد الأدنى أو أعلى.
- معرّض للخطر (At risk): المتوسط كويس بس الحضور أقل من الحد الأدنى.
- راسب (Fail): المتوسط أقل من درجة النجاح.
- الدرجات الأقل من النجاح بتظهر بالأحمر، والحضور الضعيف بكتابة حمراء.

**إدخال البيانات:** الفصل والنوع قوائم منسدلة. الدرجات بتقبل من 0 لـ 100 بس. أيام الحضور مينفعش تزيد عن أيام الفصل. لإضافة طالب: فك الحماية، انسخ آخر سطر لتحت، غيّر الرقم والخلايا الزرقاء، ووسّع نطاقات لوحة المتابعة لو عديت السطر 28.

## 2. من PDF إلى إكسل: سجل الفواتير

- **Summary**: المبيعات من غير ضريبة والضريبة والإجمالي وعدد الفواتير ومتوسط الفاتورة، ومبيعات كل عميل وكل صنف وكل أسبوع مع رسومات.
- **Invoice_Data**: كل سطر في الـPDF مكتوب زي ما هو مطبوع (الأعمدة الزرقاء). الوصف والمنطقة والمبلغ المحسوب والفرق والفحوصات والإجمالي بالضريبة معادلات.
- **Quality Check**: بيقارن المجاميع المطبوعة في الـPDF بالمجاميع اللي إكسل جمعها.
- **Lists**: نسبة الضريبة وحد التسامح في فحص المبلغ وقائمة العملاء بالمناطق وقائمة الأسعار.

**معنى نتائج الفحص**

- *MATCH*: مجموع إكسل بيساوي مجموع الـPDF.
- *PASS*: الفحص ملقاش مشكلة (مفيش أرقام فواتير مكررة ولا خلايا فاضية ولا أرقام مكتوبة كنص، والتواريخ جوه أكتوبر 2026، والأسعار زي قائمة الأسعار).
- *REVIEW*: في حاجة محتاجة نظرة. في النموذج ده الفاتورة INV-2610 مطبوعة ناقصة 90 جنيه في الـPDF (المبلغ المطبوع مش بيساوي الكمية × سعر الوحدة). السطر معلّم بالأصفر في Invoice_Data. المبلغ المطبوع اتسجل زي ما هو، والتقارير بتستخدم المبلغ المحسوب. الغلطة سايبينها قصد عشان تبين إزاي بنلاقي غلط المصدر ونوثقه.

**إضافة سطور:** فك الحماية، اكتب الفاتورة الجديدة تحت آخر سطر، وانسخ خلايا المعادلات من السطر اللي فوقه. العميل والصنف قوائم منسدلة من Lists.

## 3. تنضيف البيانات: قبل وبعد

- **Summary**: عدد السطور اللي فيها كل مشكلة، ومقارنة قبل وبعد، وأربع فحوصات ورسمة.
- **Raw_Data**: القائمة الأصلية فيها حروف كبيرة وصغيرة مخلوطة ومسافات زيادة وسبع صيغ للموبايل وأربع صيغ للتاريخ ومبالغ مكتوبة كنص وإيميلات ناقصة أو غلط وتهجئات مختلفة للمدن وعملاء متكررين. سيبها زي ما هي.
- **Clean_Data**: معادلات بتنضف كل سطر من الأصلي.
- **Final_Unique**: القائمة النضيفة من غير تكرار وجاهزة للاستيراد. الموبايل أو الإيميل الفاضي معناه إن الأصلي ناقص أو غلط ومحتاج يتطلب من العميل.
- **City_Map**: جدول بيحول كل تهجئة لمدينة واحدة. ضيف تهجئة جديدة هنا والبيانات النضيفة تتبعها.

**قواعد التنضيف**

- الاسم: شيل المسافات الزيادة واكتب أول حرف كبير في كل كلمة (TRIM وPROPER).
- الموبايل: شيل المسافات والشرط والأقواس وعلامة +. حوّل +20 و20 والصفر الناقص لصيغة 11 رقم 01xxxxxxxxx. الرقم صحيح لو 11 رقم وبيبدأ بـ 01.
- الإيميل: حروف صغيرة من غير مسافات. فاضي = Missing، ومن غير @ وبعدها نقطة = Invalid.
- المدينة: بتتطابق مع City_Map بـ VLOOKUP.
- المبلغ: شيل "EGP" والفواصل وحوّل النص لرقم.
- تاريخ الطلب: كان نص بأربع صيغ، واتحول باليد على إن 02/03/2026 يعني يوم/شهر، مش بمعادلة.
- التكرار: نفس رقم الموبايل (أو نفس الاسم لو الموبايل غلط) يعتبر تكرار، وأول إدخال هو اللي بيفضل.

**فحوصات Summary:** الأربعة لازم يبقوا PASS: الصفوف النهائية = الفريدة، والأصلية = فريدة + مكررة، مفيش مدن من غير تحويل، وكل المبالغ بقت أرقام.

**Final_Unique** فيها قيم ملصوقة مش معادلات. لو غيرت Raw_Data، فلتر Clean_Data على Duplicate? = Unique والصق القيم تاني.

</div>
