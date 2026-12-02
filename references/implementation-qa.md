# Build acceptance protocol / پروتکل اجرایی تحویل

Before delivery record each gate as PASS, FAIL, NOT RUN or NOT APPLICABLE with method/evidence. PASS requires observed results. Automated XML tests do not replace Excel calculation, visual review, or food-safety approval.
پیش از تحویل هر کنترل با نتیجه موفق، ناموفق، اجرا نشده یا نامرتبط همراه روش و شاهد ثبت شود. آزمون ساختاری جای محاسبه، رندر یا تایید ایمنی نیست.

| Gate / کنترل | Action / اقدام |
|---|---|
| G01 preservation / حفظ | compare original and result sheet count, names, raw values, IDs, formulas, charts, validation, external dependencies; explain authorized differences |
| G02 data / داده | count, units, duplicate keys, missing inputs, orphan references, range and data-type checks; preserve original |
| G03 numerical / عددی | independent calculations on realistic and adversarial rows, compare aggregate numerator/denominator, tolerance and precision |
| G04 formula / فرمول | recalc in actual target engine, inspect cached results and intentional blanks, no unexpected errors |
| G05 refresh / به‌روزرسانی | empty input, valid row, duplicate, bad date, zero denominator, month boundary, new row and capacity, change report selection |
| G06 visual / دیداری | render both languages, 80/100/125% zoom, long labels, column widths, chart labels, threshold lines, contrast, print margins |
| G07 compatibility / سازگاری | open and resave without repair in intended Excel version; preserve formulas, tables, charts, macros if applicable |
| G08 food / غذا | approved scope, method, unit, validity, revision and source; no false compliance/auto release |
| G09 privacy / محرمانگی | remove secrets, actual customer data from public examples, unapproved external paths and metadata |
| G10 usability / کاربرد | show where to paste data, input columns, date format, selection values, refresh, limitations, how to enlarge capacity |

For a workbook modification, do not delete unknown features to make an automated validator happy. Test a copy. In final report disclose excluded rows, unsupported features, manual tasks, and decisions not explicitly requested.
در تغییر فایل، قابلیت نامعلوم برای رفع خطای اسکن حذف نشود؛ نسخه جداگانه. در گزارش نهایی ردیف مستثنا، امکانات پشتیبانی‌نشده، کار دستی و تصمیم مفروض صریح باشند.

### Generated production template / قالب تولید
Run generator with the intended locale, calendar and year. The legacy generation path has a capacity-bounded blank table (historical default 500 rows); the draft native-table pilot has a different initial capacity and calculated-column metadata. Confirm which path is selected. It creates a blank table, native editable chart, report controls for all/month/quarter, calculated row validity, balance and summary formulas. Excel recalculates on open. Formula caches intentionally start blank or zero only where count is legitimately zero. For the capacity-bounded legacy path, enter data into existing blank input rows; do not paste over formula columns. If exceeding capacity, regenerate with larger capacity and transfer only input columns after backup. This avoids claiming dynamic row extension that has not been tested. Calendar is limited to the chosen year. Data outside year are explicitly invalid. No legal limit or release decision is generated.
قالب خالی با ظرفیت مشخص (پیش‌فرض ۵۰۰)، جدول، نمودار واقعی، انتخاب کل/ماه/فصل، کنترل ردیف و تراز. پس از بازکردن اکسل محاسبه مجدد؛ داده فقط در ستون ورودی و ردیف رزرو. برای افزایش ظرفیت پس از بکاپ فایل جدید ساخته و فقط ورودی منتقل شود. تقویم یک سال انتخابی؛ خارج از سال نامعتبر. حد قانونی یا آزادسازی ندارد.

## Draft P08 review
Use the [acceptance matrix](acceptance-matrix.md) and `scripts/qa_batch.py` for the generated new-path fixtures. Structural PASS is not real Excel PASS. Native table growth, actual recalculation, print, desktop/mobile rendering, performance and legacy migration remain open until observed. Do not mark a draft fixture accepted from cached values alone.
