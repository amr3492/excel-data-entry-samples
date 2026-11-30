# Excel Data Entry Samples

Three practice Excel workbooks and one source PDF. **All names, phone numbers, emails and amounts are made up.** There are no client names and no real data. Every workbook is labeled SAMPLE, uses no macros, and opens in Excel and LibreOffice.

Full instructions: [USER_GUIDE.md](USER_GUIDE.md) (English and Arabic) or [USER_GUIDE.pdf](USER_GUIDE.pdf).

## Files

### 1. `SAMPLE_Client_Student_Management_System.xlsx`
A school records system in one file.

| Sheet | What it does |
|---|---|
| Dashboard | Students, pass rate, average score, average attendance, students needing attention, top student, a table per class, subject averages, grade distribution, top 5, three charts |
| Students | One row per student: name, class, gender, five marks, days present. Calculates total, average, grade, attendance %, result and rank |
| Student Card | Report card for any Student ID chosen from a dropdown, with marks next to the class average |
| Settings | Pass mark, minimum attendance, days in term, grade scale, class list |

### 2. `SAMPLE_Client_PDF_to_Excel_Invoice_Register.xlsx`
A two-page PDF invoice register (`SAMPLE_Invoice_Register_Oct2026.pdf`) typed into Excel and checked against the PDF.

| Sheet | What it does |
|---|---|
| Summary | Sales, VAT, totals, sales by customer, item and week, with charts |
| Invoice_Data | Every PDF line as printed, plus lookups, recalculated amounts, difference and price checks |
| Quality Check | Compares PDF totals with Excel totals and runs row checks. One printed amount in the PDF is wrong on purpose and is flagged |
| Lists | VAT rate, customers, price list |

### 3. `SAMPLE_Client_Data_Cleaning_Before_After.xlsx`
A messy customer list cleaned with formulas.

| Sheet | What it does |
|---|---|
| Summary | Count of each problem, before and after, checks, chart |
| Raw_Data | The original messy list, unchanged |
| Clean_Data | Formulas that fix names, phones, emails, cities and amounts and flag repeats |
| Final_Unique | The clean list without repeats |
| City_Map | Lookup table of city spellings |

Excel features used: VLOOKUP, INDEX/MATCH, SUMIFS, COUNTIFS, AVERAGEIFS, RANK, TRIM, PROPER, SUBSTITUTE, nested IF, named ranges, data validation dropdowns, conditional formatting, charts, protected formula cells (no password).

---

<div dir="rtl">

# نماذج إدخال بيانات في إكسل

ثلاث ملفات إكسل للتدريب وملف PDF واحد. **كل الأسماء والأرقام والإيميلات والمبالغ خيالية.** مفيش أسماء عملاء ولا بيانات حقيقية. كل ملف عليه كلمة SAMPLE، ومفيهوش ماكرو، وبيفتح على إكسل وLibreOffice.

الشرح الكامل: [USER_GUIDE.md](USER_GUIDE.md) (إنجليزي وعربي) أو [USER_GUIDE.pdf](USER_GUIDE.pdf).

## الملفات

### 1. `SAMPLE_Client_Student_Management_System.xlsx`
نظام سجلات مدرسة في ملف واحد.

- **Dashboard**: عدد الطلاب ونسبة النجاح ومتوسط الدرجات والحضور واللي محتاجين متابعة والأول، وجدول لكل فصل ومتوسط المواد وتوزيع التقديرات وأفضل 5 وثلاث رسومات.
- **Students**: سطر لكل طالب (الاسم والفصل والنوع وخمس درجات وأيام الحضور). بيحسب المجموع والمتوسط والتقدير ونسبة الحضور والنتيجة والترتيب.
- **Student Card**: شهادة أي طالب من رقمه في قائمة منسدلة، مع درجاته جنب متوسط الفصل.
- **Settings**: درجة النجاح وأقل نسبة حضور وأيام الفصل ومقياس التقديرات وقائمة الفصول.

### 2. `SAMPLE_Client_PDF_to_Excel_Invoice_Register.xlsx`
سجل فواتير PDF من صفحتين (`SAMPLE_Invoice_Register_Oct2026.pdf`) اتكتب في إكسل واتراجع على الـPDF.

- **Summary**: المبيعات والضريبة والإجماليات ومبيعات كل عميل وصنف وأسبوع مع رسومات.
- **Invoice_Data**: كل سطر من الـPDF زي ما هو مطبوع، مع بحث ومبلغ محسوب وفرق وفحص أسعار.
- **Quality Check**: بيقارن مجاميع الـPDF بمجاميع إكسل ويعمل فحوصات على السطور. في مبلغ مطبوع غلط في الـPDF قصدًا وهو معلّم.
- **Lists**: نسبة الضريبة والعملاء وقائمة الأسعار.

### 3. `SAMPLE_Client_Data_Cleaning_Before_After.xlsx`
قائمة عملاء مكركبة اتنضفت بمعادلات.

- **Summary**: عدد كل مشكلة قبل وبعد وفحوصات ورسمة.
- **Raw_Data**: القائمة الأصلية زي ما هي.
- **Clean_Data**: معادلات بتصلح الأسماء والموبايلات والإيميلات والمدن والمبالغ وبتعلّم المكرر.
- **Final_Unique**: القائمة النضيفة من غير تكرار.
- **City_Map**: جدول تهجئات المدن.

الدوال المستخدمة: VLOOKUP وINDEX/MATCH وSUMIFS وCOUNTIFS وAVERAGEIFS وRANK وTRIM وPROPER وSUBSTITUTE وIF المتداخلة، وأسماء النطاقات والقوائم المنسدلة والتنسيق الشرطي والرسوم وحماية الخلايا (من غير كلمة سر).

</div>
