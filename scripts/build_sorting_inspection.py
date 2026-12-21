"""Build a blank or synthetic Persian shipment inspection and sorting workbook."""
import argparse
from pathlib import Path

from xlsxwriter import Workbook


LOT = ("شناسه محموله", "نام ماده", "وزن ورودی (کیلوگرم)", "نتیجه بازرسی",
       "ناخالصی مشاهده‌شده", "یادداشت بازرسی", "کنترل بازرسی", "تعداد نوبت",
       "ضایعات محموله (کیلوگرم)", "زمان خالص محموله (دقیقه)",
       "نفرساعت محموله", "درصد ضایعات محموله")
RUN = ("شناسه نوبت", "شناسه محموله", "روش سورت", "ضایعات نوبت (کیلوگرم)",
       "زمان کل (دقیقه)", "توقف (دقیقه)", "تعداد نفر", "یادداشت نوبت",
       "کنترل اتصال", "ضایعات معتبر (کیلوگرم)", "زمان خالص (دقیقه)", "نفرساعت")
MATERIAL = ("نام ماده", "موارد کیفی مهم", "ناخالصی های موجود", "نحوه سورت", "توضیحات")

DEMO_LOTS = [
    ("001", "ماده آزمایشی الف", 100, "بازرسی شد", "خرده چوب"),
    ("002", "ماده آزمایشی ب", 50, "بازرسی شد"),
    ("003", "ماده آزمایشی الف", 25, "در انتظار سورت"),
    ("004", "ماده آزمایشی ب", 0, "ثبت وزن صفر"),
]
DEMO_RUNS = [
    ("01", "001", "دستی", 5, 60, 10, 3),
    ("02", "001", "بوجاری", 2, 40, 5, 2),
    ("03", "002", "دستی", 0, 15, 15, 0),
    ("04", "004", "دستی", 0, 0, 0, 1),
]


def col(table, header):
    return f"{table}[{header}]"


def row(header):
    return f"[@[{header}]]"


def matches(table, header, value):
    return f"--IFERROR(EXACT({col(table, header)},{value}),FALSE)"


def text_present(ref):
    return f"AND(ISTEXT({ref}),LEN(TRIM({ref}))>0)"


def nonnegative(ref):
    return f"AND(ISNUMBER({ref}),{ref}>=0)"


def lot_formulas():
    key, material, weight = map(row, LOT[:3])
    related = matches("SortingRuns", RUN[1], key)
    status, count, waste, _, _, _ = map(row, LOT[6:])
    formulas = [
        f'IFERROR(IF(COUNTA([@[{LOT[0]}]:[{LOT[5]}]])=0,"",'
        f'IF(AND({text_present(key)},{text_present(material)},{nonnegative(weight)},'
        f'SUMPRODUCT({matches("Inspections", LOT[0], key)})=1),"معتبر","بازبینی")),"بازبینی")',
        f'IF({status}="معتبر",SUMPRODUCT({related}),"")',
    ]
    for metric in RUN[9:]:
        values = col("SortingRuns", metric)
        total = f"SUMPRODUCT({related},{values})"
        # A zero observed in every linked run is a complete zero; missing
        # values or invalid links block the corresponding lot metric.
        reconciled = f",{total}<={weight}" if metric == RUN[9] else ""
        formulas.append(
            f'IF(AND(ISNUMBER({count}),{count}>0,'
            f'SUMPRODUCT({related},--ISNUMBER({values}))={count}{reconciled}),{total},"")'
        )
    formulas.append(f'IF(AND(ISNUMBER({waste}),{weight}>0),{waste}/{weight},"")')
    return formulas


def run_formulas():
    key, lot, _, waste, gross, stopped, people = map(row, RUN[:7])
    status, _, net, _ = map(row, RUN[8:])
    return [
        f'IFERROR(IF(COUNTA([@[{RUN[0]}]:[{RUN[7]}]])=0,"",'
        f'IF(AND({text_present(key)},{text_present(lot)},'
        f'SUMPRODUCT({matches("SortingRuns", RUN[0], key)})=1,'
        f'SUMPRODUCT({matches("Inspections", LOT[0], lot)},'
        f'--({col("Inspections", LOT[6])}="معتبر"))=1),"معتبر","بازبینی")),"بازبینی")',
        f'IFERROR(IF(AND({status}="معتبر",{nonnegative(waste)}),{waste},""),"")',
        f'IFERROR(IF(AND({status}="معتبر",{nonnegative(gross)},{nonnegative(stopped)},'
        f'{stopped}<={gross}),{gross}-{stopped},""),"")',
        f'IFERROR(IF(AND(ISNUMBER({net}),{nonnegative(people)},{people}=INT({people})),'
        f'{net}*{people}/60,""),"")',
    ]


def write_table(sheet, name, headers, inputs, rows, formulas, caches, formats):
    row_count = max(1, len(rows))
    columns = [{"header": header, "format": fmt} for header, fmt in zip(headers, formats)]
    for column, expression in zip(columns[inputs:], formulas):
        column["formula"] = "=" + expression
    sheet.add_table(3, 0, 3 + row_count, len(headers) - 1,
                    {"name": name, "style": "Table Style Medium 4", "columns": columns})
    for index in range(row_count):
        for j, value in enumerate(rows[index] if rows else ()):
            sheet.write(4 + index, j, value, formats[j])
        for j, expression in enumerate(formulas, inputs):
            cache = caches[index][j - inputs] if caches else ""
            sheet.write_formula(4 + index, j, "=" + expression, formats[j], cache)
    sheet.freeze_panes(4, 1)
    sheet.repeat_rows(0, 3)
    sheet.set_landscape()
    sheet.fit_to_pages(1, 0)


def write_report(sheet, demo, label, number, percent, note):
    inspected = col("Inspections", LOT[6])
    sorting = col("SortingRuns", RUN[8])
    weight = col("Inspections", LOT[2])
    sessions = col("Inspections", LOT[7])
    waste, net, labor = (col("Inspections", header) for header in LOT[8:11])
    complete = 'AND(B7=0,B9=0,B8>0'
    sorted_lots = f'COUNTIF({sessions},">0")'
    metrics = [
        ("محموله معتبر", f'COUNTIF({inspected},"معتبر")', 4, number),
        ("بازرسی نیازمند بازبینی", f'COUNTIF({inspected},"بازبینی")', 0, number),
        ("نوبت سورت متصل و یکتا", f'COUNTIF({sorting},"معتبر")', 4, number),
        ("نوبت نیازمند بازبینی اتصال یا شناسه", f'COUNTIF({sorting},"بازبینی")', 0, number),
        ("وزن کل محموله‌های ثبت‌شده (کیلوگرم)", f'IF(AND(B6>0,B7=0),SUM({weight}),"")', 175, number),
        ("وزن محموله‌های دارای سورت (کیلوگرم)",
         f'IF({complete}),SUMIF({sessions},">0",{weight}),"")', 150, number),
        ("ضایعات وزنی سورت (کیلوگرم)",
         f'IF({complete},COUNT({waste})={sorted_lots}),SUM({waste}),"")', 7, number),
        ("درصد ضایعات از وزن محموله‌های دارای سورت",
         'IF(AND(ISNUMBER(B12),B11>0),B12/B11,"")', 7 / 150, percent),
        ("زمان خالص نوبت‌ها (دقیقه)",
         f'IF({complete},COUNT({net})={sorted_lots}),SUM({net}),"")', 85, number),
        ("نفرساعت سورت",
         f'IF({complete},COUNT({labor})={sorted_lots}),SUM({labor}),"")', 220 / 60, number),
        ("محموله دارای سورت با داده محاسباتی ناقص یا نامعتبر",
         f'SUMPRODUCT(--ISNUMBER({sessions}),--({sessions}>0),'
         f'--((ISNUMBER({waste})*ISNUMBER({net})*ISNUMBER({labor}))=0))', 0, number),
    ]
    for index, (name, expression, cache, fmt) in enumerate(metrics, 5):
        sheet.write_string(index, 0, name, label)
        sheet.write_formula(index, 1, "=" + expression, fmt, cache if demo else (0 if index in (5, 6, 7, 8, 15) else ""))
    for index, line in enumerate((
        "در «بازرسی محموله» برای هر محموله یک ردیف و در «نوبت‌های سورت» برای هر نوبت یک ردیف ثبت کنید.",
        "شناسه‌ها متن و حساس به حروف‌اند. ستون‌های فیروزه‌ای محاسباتی‌اند. برای ورود داده، ردیف‌های خود جدول را گسترش دهید.",
        "ضایعات هر نوبت فقط وزن تازه جداشده است. درصد کل بر وزن یکتای محموله‌های دارای سورت تقسیم می‌شود.",
        "زمان خالص = زمان کل − توقف. نفرساعت = زمان خالص × تعداد نفر ÷ ۶۰. در صورت تغییر تعداد نفر، نوبت را جدا ثبت کنید.",
        "صفر را صریح ثبت کنید. خانه خالی یعنی مقدار ثبت نشده. اگر یکی از نوبت‌ها مقدار معتبر نداشته باشد، جمع همان شاخص خالی است.",
        "پوشش گزارش فقط ردیف‌های ثبت‌شده است. وضعیت بازرسی و تصمیم محموله را مسئول مربوط ثبت می‌کند.",
        "«مرجع مواد» برای مراجعه است. معیارها و روش‌ها باید از جدول مصوب تکمیل شوند.",
    ), 18):
        sheet.merge_range(index, 0, index, 1, line, note)
        sheet.set_row(index, 29)


def build(path, *, demo=False):
    path = Path(path)
    if path.exists() or path.suffix.lower() != ".xlsx":
        raise ValueError("Choose a new XLSX output path")
    with Workbook(str(path), {"strings_to_formulas": False, "strings_to_urls": False}) as workbook:
        workbook.set_properties({"title": "بازرسی محموله و تحلیل زمان و ضایعات سورت"})
        title = workbook.add_format({"font_name": "Tahoma", "bold": True, "font_size": 16,
                                     "font_color": "#FFFFFF", "bg_color": "#174641", "valign": "vcenter"})
        note = workbook.add_format({"font_name": "Tahoma", "font_color": "#174641",
                                    "text_wrap": True, "valign": "vcenter", "bg_color": "#F3F8F6"})
        label = workbook.add_format({"font_name": "Tahoma", "valign": "vcenter", "bottom": 1,
                                     "bottom_color": "#DCE8E4"})
        identifier = workbook.add_format({"font_name": "Tahoma", "num_format": "@"})
        text = workbook.add_format({"font_name": "Tahoma", "text_wrap": True, "valign": "vcenter"})
        number = workbook.add_format({"font_name": "Tahoma", "num_format": "#,##0.00",
                                      "bg_color": "#E3F4EF", "valign": "vcenter"})
        percent = workbook.add_format({"font_name": "Tahoma", "num_format": "0.00%",
                                       "bg_color": "#E3F4EF"})
        calc_text = workbook.add_format({"font_name": "Tahoma", "bg_color": "#E3F4EF"})
        report, lots, runs, materials = (workbook.add_worksheet(name) for name in
                                         ("گزارش", "بازرسی محموله", "نوبت‌های سورت", "مرجع مواد"))
        for sheet, last, heading, widths in (
            (report, 1, "گزارش بازرسی محموله و سورت", (57, 24)),
            (lots, 11, "ثبت بازرسی محموله", (17, 22, 25, 24, 29, 28, 19, 15, 30, 30, 22, 26)),
            (runs, 11, "ثبت نوبت‌های سورت", (16, 17, 19, 28, 20, 17, 15, 27, 18, 28, 23, 19)),
            (materials, 4, "مرجع معیارها و روش سورت مواد", (26, 43, 40, 33, 47)),
        ):
            sheet.right_to_left()
            sheet.hide_gridlines(2)
            sheet.set_default_row(23)
            sheet.set_row(0, 35)
            sheet.merge_range(0, 0, 0, last, heading, title)
            message = "نمونه آزمایشی — همه داده‌ها ساختگی‌اند" if demo else "نسخه خالی — فقط دادهٔ ثبت‌شده را وارد کنید"
            sheet.merge_range(1, 0, 1, last, message, note)
            for index, width in enumerate(widths):
                sheet.set_column(index, index, width)

        lot_cache = [("معتبر", 2, 7, 85, 220 / 60, .07), ("معتبر", 1, 0, 0, 0, 0),
                     ("معتبر", 0, "", "", "", ""), ("معتبر", 1, 0, 0, 0, "")]
        run_cache = [("معتبر", 5, 50, 2.5), ("معتبر", 2, 35, 70 / 60),
                     ("معتبر", 0, 0, 0), ("معتبر", 0, 0, 0)]
        write_table(lots, "Inspections", LOT, 6, DEMO_LOTS if demo else [], lot_formulas(),
                    lot_cache if demo else [], [identifier, text, None, text, text, text, calc_text, *[number]*4, percent])
        write_table(runs, "SortingRuns", RUN, 8, DEMO_RUNS if demo else [], run_formulas(),
                    run_cache if demo else [], [identifier, identifier, text, None, None, None, None, text, calc_text, *[number]*3])
        examples = [
            ("ماده آزمایشی الف", "نمونه معیار ظاهری", "خرده چوب", "دستی و بوجاری", "فقط برای آزمون فایل"),
            ("ماده آزمایشی ب", "", "نمونه ناخالصی", "دستی", ""),
        ] if demo else []
        write_table(materials, "MaterialReference", MATERIAL, 5, examples, [], [], [text]*5)
        materials.merge_range(2, 0, 2, 4, "محل درج جدول مصوب ۶۰ ماده با حفظ متن و خانه‌های خالی.", note)
        for sheet, first, last, validation in ((lots, 2, 2, "decimal"), (runs, 3, 5, "decimal"), (runs, 6, 6, "integer")):
            sheet.data_validation(4, first, 1048575, last, {
                "validate": validation, "criteria": ">=", "value": 0,
                "error_title": "مقدار نامعتبر", "error_message": "عدد نامنفی وارد کنید.",
            })
        write_report(report, demo, label, number, percent, note)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    parser.add_argument("--demo", action="store_true")
    args = parser.parse_args()
    build(args.output, demo=args.demo)
