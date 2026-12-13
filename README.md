# تنظيف ملف مبيعات شهري وتقرير إكسل جاهز · Monthly sales cleanup and a ready Excel report

[العربية](#arabic) · [English](#english)

---

<a id="arabic" name="arabic"></a>
## العربية

سكربت واحد يأخذ ملف المبيعات الشهري كما يصل من الفروع، فوضويًا كما هو، ويُخرج منه تقرير إكسل جاهزًا: ورقة بيانات نظيفة، وورقة ملخص تضم المؤشرات والرسوم، وسجل يوضح بدقة ما تم تصحيحه وعدد الصفوف في كل خطوة.

الفكرة أن هذا ليس تنظيفًا لمرة واحدة. السكربت نفسه يعمل على ملف الشهر القادم، فتحصل على التقرير في دقيقة بدلًا من تكرار العمل اليدوي كل شهر. تضبطه مرة واحدة على شكل ملفك، وبعد ذلك لا حاجة إلى أي تنظيف يدوي.

### المشكلة التي يحلها

ملف المبيعات يُرسل من أكثر من مصدر، وبعد شهور يصبح فيه:

- صفوف مكررة: الفاتورة نفسها واردة مرتين، وأحيانًا مرة مكتوبة `INV-2026-1003` ومرة `inv-2026-1003`.
- خلايا فارغة في المدينة والمندوب والكمية والسعر والحالة.
- تواريخ بأربع صيغ مختلفة في العمود نفسه: `2026-02-14` و `14/02/2026` و `14 فبراير 2026` ورقم إكسل مثل `46086`.
- أسماء عملاء مكتوبة بأشكال مختلفة: `شركة النور للتجارة` و `شركه النور للتجاره` و `النور للتجارة`.
- أرقام مخزنة كنص: `1,250.00` و `"12 "` و `"١٨"` بالأرقام الهندية.
- عمود الإجمالي فارغ في بعض الصفوف، وخاطئ في بعضها الآخر.

يدويًا يستغرق ذلك ساعتين كل شهر، وفي النهاية يبقى الرقم غير مضمون. السكربت ينفذ الخطوات نفسها بالترتيب نفسه في كل مرة، ويخبرك بما فعله.

### الملفات

| الملف | الوصف |
|---|---|
| `sales_raw.xlsx` | ملف المبيعات الفوضوي (بيانات تجريبية). افتحه لترى المشكلة بنفسك. |
| `clean_sales.py` | السكربت: يقرأ، وينظف، ويكتب التقرير. |
| `sales_report.xlsx` | الناتج: `الملخص` + `البيانات النظيفة` + `سجل التغييرات`. |
| `change_log.txt` | السجل نفسه كنص، مفيد إذا أردت إرسال التغييرات إلى أحد. |
| `before.png` | صورة الملف الفوضوي قبل التنظيف. |
| `after.png` | صورة ورقة الملخص بعد التنظيف. |
| `after_tables.png` | صورة جداول أعلى العملاء والمنتجات وحالات الفواتير. |
| `requirements.txt` | المكتبات المطلوبة. |

### طريقة التشغيل

```
pip install -r requirements.txt
python clean_sales.py
```

وبشكل افتراضي يقرأ `sales_raw.xlsx` ويكتب `sales_report.xlsx` و `change_log.txt` في المجلد نفسه. لاستخدام ملفات أخرى:

```
python clean_sales.py --input sales_2026_07.xlsx --output report_2026_07.xlsx --log log_2026_07.txt
```

مدة التشغيل على 100 صف: أقل من ثانية.

### قبل وبعد

قبل، الملف كما وصل:

![ملف المبيعات قبل التنظيف](before.png)

بعد، ورقة الملخص: المؤشرات، والمبيعات الشهرية، ورسمان.

![ورقة الملخص بعد التنظيف](after.png)

وجداول الملخص: أعلى العملاء، والمنتجات، وحالات الفواتير.

![جداول أعلى العملاء والمنتجات والحالات](after_tables.png)

### ما تم تنفيذه في الملف التجريبي

هذه أرقام آخر تشغيل على `sales_raw.xlsx`، وهي نفسها التي تظهر في ورقة `سجل التغييرات` داخل التقرير:

| التغيير | العدد |
|---|---|
| صفوف مقروءة بعد حذف الصفوف الفارغة | 111 |
| عنوان عمود كان يحتوي مسافات زائدة | 1 |
| خلايا نصية نُظفت من المسافات الزائدة | 35 |
| تواريخ مقروءة من صيغ مختلفة | 52 |
| خلايا رقمية كانت نصًا فحُوّلت | 41 |
| أسماء عملاء وُحّدت | 8 أسماء من 22 شكلًا |
| مدن وُحّدت | 6 مدن من 8 أشكال |
| مدن ناقصة استُكملت من مدينة العميل نفسه | 4 |
| كميات ناقصة | 3 |
| أسعار ناقصة عُوّضت بوسيط سعر المنتج نفسه | 2 |
| مندوبون ناقصون سُجلوا «غير محدد» | 13 |
| حالات ناقصة سُجلت «غير محدد» | 6 |
| إجماليات أُعيد حسابها | 32 (منها 25 خلية فارغة) |
| صفوف مكررة حُذفت | 15 |
| **الصفوف في التقرير النهائي** | **96** |

النتيجة: 96 فاتورة، وإجمالي مبيعات 182,834، و8 عملاء، ونسبة مرتجعات 11.7% من المبيعات. وهذه الأرقام مطابقة لورقة البيانات النظيفة، لأن الملخص يُحسب منها لا من الملف الأصلي.

### القواعد التي يتبعها السكربت

هذه القواعد مكتوبة في الكود ويمكن تغييرها في دقائق إذا كانت سياسة الشركة مختلفة:

- **التواريخ:** يوم/شهر/سنة (الترتيب المصري) إذا كانت الصيغة ملتبسة، وليس شهر/يوم/سنة. ويقرأ أيضًا صيغة ISO والأشهر بالعربية وأرقام إكسل.
- **الكمية الناقصة:** تُعوَّض بـ 1، وتُسجل في السجل حتى تراجعها.
- **السعر الناقص:** يُعوَّض بوسيط سعر المنتج نفسه في الملف نفسه.
- **المدينة الناقصة:** تُؤخذ من المدينة الأكثر تكرارًا للعميل نفسه.
- **المندوب والحالة الناقصان:** يُسجلان «غير محدد» بدلًا من التخمين.
- **الإجمالي:** يُحسب من جديد `الكمية × سعر الوحدة` في كل صف، وتُقارن به القيمة القديمة، ويعدّ السجل الصفوف التي كان الإجمالي القديم فيها فارغًا أو مختلفًا.
- **التكرار:** يُعدّ الصف مكررًا إذا تطابق رقم الفاتورة والتاريخ والعميل والمنتج والكمية بعد التنظيف.
- **أسماء العملاء:** تُوحَّد بعد حذف كلمات مثل «شركة» و«مؤسسة» و«للتجارة»، وتوحيد الألف والتاء المربوطة والياء، وتقريب الأسماء المتشابهة، والاسم الظاهر هو الأكثر كتابةً في الملف.

### ملاحظات على البيانات

- كل الأسماء والأرقام في `sales_raw.xlsx` وهمية، والملف نفسه مكتوب فيه أنه بيانات تجريبية.
- الرسم البياني داخل التقرير بعناوين عربية، ويُعرض بشكل صحيح في Excel و LibreOffice. إذا رغبت في تصدير الرسم كصورة PNG بعناوين إنجليزية أستطيع تنفيذ ذلك.
- إذا وصل الملف بشكل مختلف (لا يوجد صف عناوين واضح، أو عمود مطلوب ناقص)، يتوقف السكربت ويذكر المشكلة بالعربية بدلًا من التخمين.

### اللغة والتسليم

التسليم متاح بالعربية أو بالإنجليزية. الكود والتعليقات بالإنجليزية، والتقرير والسجل والـ README بالعربية، وأستطيع تسليم العمل نفسه بتقرير وتوثيق إنجليزي بالكامل أو عربي بالكامل، حسب ما تفضل.

---

<a id="english" name="english"></a>
## English

One Python script takes the monthly sales file as it arrives from the branches, messy as it is, and turns it into a finished Excel report: a cleaned data sheet, a summary sheet with the KPIs and charts, and a change log that says exactly what was fixed and how many rows each step touched.

The point is that this is not a one-off cleanup. The same script runs on next month's file, so you get the report in under a minute instead of repeating the same manual work every month. Set it up once against your file layout, and there is no manual cleanup after that.

### The problem it solves

The sales file comes in from more than one source, and after a few months it contains:

- Duplicate rows: the same invoice entered twice, sometimes once as `INV-2026-1003` and once as `inv-2026-1003`.
- Empty cells in city, sales rep, quantity, price and status.
- Dates in four different formats in the same column: `2026-02-14`, `14/02/2026`, `14 فبراير 2026`, and an Excel serial number such as `46086`.
- Customer names spelled several ways: `شركة النور للتجارة`, `شركه النور للتجاره` and `النور للتجارة`.
- Numbers stored as text: `1,250.00`, `"12 "`, and `"١٨"` in Arabic-Indic digits.
- A total column that is empty on some rows and wrong on others.

Done by hand this is two hours a month, and the number is still not guaranteed at the end. The script runs the same steps in the same order every time, and tells you what it did.

### Files

| File | What it is |
|---|---|
| `sales_raw.xlsx` | The messy sales file (demo data). Open it and you can see the problem yourself. |
| `clean_sales.py` | The script: reads, cleans, writes the report. |
| `sales_report.xlsx` | The output: `الملخص` (summary) + `البيانات النظيفة` (clean data) + `سجل التغييرات` (change log). |
| `change_log.txt` | The same log as plain text, handy if you want to send the changes to someone. |
| `before.png` | The messy file before cleaning. |
| `after.png` | The summary sheet after cleaning. |
| `after_tables.png` | The top customers, products and invoice status tables. |
| `requirements.txt` | The required libraries. |

### How to run

```
pip install -r requirements.txt
python clean_sales.py
```

By default it reads `sales_raw.xlsx` and writes `sales_report.xlsx` and `change_log.txt` in the same folder. For other files:

```
python clean_sales.py --input sales_2026_07.xlsx --output report_2026_07.xlsx --log log_2026_07.txt
```

Run time on 100 rows: under a second.

### Before and after

Before, the file as it arrived:

![The sales file before cleaning](before.png)

After, the summary sheet: KPIs, monthly sales, and two charts.

![The summary sheet after cleaning](after.png)

And the summary tables: top customers, products, and invoice status.

![Top customers, products and status tables](after_tables.png)

### What it fixed in the sample file

These are the figures from the last run on `sales_raw.xlsx`, and they are the same ones that appear in the `سجل التغييرات` sheet inside the report:

| Change | Count |
|---|---|
| Rows read after dropping blank rows | 111 |
| Column header with stray spaces fixed | 1 |
| Text cells trimmed of extra spaces | 35 |
| Dates parsed from different formats | 52 |
| Numeric cells stored as text, converted | 41 |
| Customer names unified | 8 customers from 22 spellings |
| Cities unified | 6 cities from 8 spellings |
| Missing cities filled from the same customer's city | 4 |
| Missing quantities | 3 |
| Missing prices filled with the same product's median price | 2 |
| Missing sales reps recorded as "غير محدد" (not specified) | 13 |
| Missing statuses recorded as "غير محدد" (not specified) | 6 |
| Totals recalculated | 32 (25 of them were empty) |
| Duplicate rows removed | 15 |
| **Rows in the final report** | **96** |

The result: 96 invoices, 182,834 in total sales, 8 customers, and a return rate of 11.7% of sales. Those figures match the clean data sheet, because the summary is computed from it and not from the original file.

### The rules the script follows

These rules are written in the code and can be changed in minutes if your policy is different:

- **Dates:** day/month/year (Egyptian order) when the format is ambiguous, never month/day/year. It also reads ISO dates, Arabic month names and Excel serial numbers.
- **Missing quantity:** filled with 1, and recorded in the log so you can check it.
- **Missing price:** filled with the median price of the same product in the same file.
- **Missing city:** taken from the most frequent city for the same customer.
- **Missing rep or status:** recorded as "غير محدد" (not specified) instead of guessing.
- **Total:** recalculated as quantity × unit price on every row, the old value is compared against it, and the log counts the rows whose old total was empty or different.
- **Duplicates:** a row counts as a duplicate when invoice number, date, customer, product and quantity all match after cleaning.
- **Customer names:** unified by dropping words like "شركة" (company) and "للتجارة" (trading), normalising the Arabic letter forms, and matching close spellings; the displayed name is the most common spelling in the file.

### Notes on the data

- Every name and number in `sales_raw.xlsx` is fictitious, and the file itself says it is demo data.
- The charts inside the report have Arabic titles and display correctly in Excel and LibreOffice. If you prefer the charts exported as PNG images with English titles, I can do that.
- If a file arrives in a different shape (no clear header row, or a required column missing), the script stops and names the problem in Arabic instead of guessing.

### Language and delivery

Delivery is available in Arabic or English. The code and comments are in English, while the report, the change log and this README are in Arabic. I can deliver the same work with a fully English report and documentation, or fully Arabic, whichever suits you.
