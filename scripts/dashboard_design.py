"""Shared, formula-linked executive overview for existing workbook generators.

Original worksheets and cell addresses stay intact. Dashboard formulas only read
existing validated results, and never create substitute data or acceptance limits.
"""
from workbook_locale import scope_name, unit_name, currency_name
from layout_engine import DashboardLayout, card_slots

NUM = '#,##0.00;[Red](#,##0.00);0.00'
INT = '#,##0'
PCT = '0.00%'

def translate(lang, en, fa):
    return en if lang == "en" else fa if lang == "fa" else fa + " / " + en

def report_label(workbook, lang, color):
    return workbook.add_format({
        "font_name": "Calibri" if lang == "en" else "Tahoma",
        "font_size": 11, "font_color": color["text"], "bg_color": color["surface"],
        "bold": True, "text_wrap": True, "valign": "vcenter",
        "align": "left" if lang == "en" else "right",
        "bottom": 1, "bottom_color": color["border"],
    })

def polish_chart(chart, lang, color):
    font = "Calibri" if lang == "en" else "Tahoma"
    chart.set_chartarea({"fill": {"color": color["background"]},
                         "border": {"color": color["border"]}})
    chart.set_plotarea({"fill": {"color": color["background"]}, "border": {"none": True}})
    chart.set_style(10)
    # Existing explicit series, axes, legend and units remain defined by callers.

def dashboard(workbook, lang, family, year, calendar, color, *, scope="", unit="", currency="", statuses=None, theme=None):
    tr = lambda en, fa: translate(lang, en, fa)
    rtl = lang != "en"
    font = "Tahoma" if rtl else "Calibri"
    align = "right" if rtl else "left"
    calendar_label = tr("Jalali", "شمسی") if calendar == "jalali" else tr("Gregorian", "میلادی")
    titles = {
        "production": ("Production overview", "داشبورد مدیریت تولید"),
        "planning": ("Capacity and planning overview", "داشبورد برنامه‌ریزی و ظرفیت"),
        "quality": ("Quality and CAPA overview", "داشبورد کنترل کیفیت و اقدامات اصلاحی"),
        "pnl": ("Profit and loss overview", "داشبورد سود و زیان"),
        "cost": ("Manufacturing cost overview", "داشبورد بهای تمام‌شده و قیمت‌گذاری"),
        "enterprise": ("Enterprise performance overview", "داشبورد عملکرد سازمان"),
    }
    links = {
        "production": ["Report", "Data", "Calendar"],
        "planning": ["Report", "Plan", "Equipment", "OPC_FPC", "Calendar"],
        "quality": ["Report", "Checks", "CAPA", "Calendar"],
        "pnl": ["Report", "Inputs", "Calendar"],
        "cost": ["Report", "Inputs", "Calendar"],
        "enterprise": ["Scorecard", "Trend", "Inputs", "Catalog", "Calendar"],
    }
    link_names = {"Report": ("Detailed report", "گزارش تفصیلی"),
                  "Data": ("Data entry", "ورود داده"), "Inputs": ("Inputs", "ورودی‌ها"),
                  "Plan": ("Production plan", "ثبت برنامه"), "Equipment": ("Equipment OEE", "تجهیزات"),
                  "OPC_FPC": ("Process register", "فرآیندها"), "Checks": ("Inspections", "کنترل‌ها"),
                  "CAPA": ("Corrective actions", "اقدامات اصلاحی"), "Scorecard": ("Scorecard", "کارنامه شاخص‌ها"),
                  "Trend": ("KPI trend", "روند شاخص"), "Catalog": ("KPI dictionary", "فرهنگ شاخص"),
                  "Calendar": ("Calendar", "تقویم")}
    # Numeric cards use ISNUMBER to distinguish missing results from genuine zero.
    cards = {
        "production": [
            ("External input (kg)", "ورودی خارجی (کیلو)", "Report!B9", NUM),
            ("Good output (kg)", "خروجی سالم (کیلو)", "Report!B10", NUM),
            ("Physical waste (kg)", "ضایعات (کیلو)", "Report!B11", NUM),
            ("Waste rate", "درصد ضایعات", "Report!B15", PCT),
            ("Labor hours", "نفرساعت مؤثر", "Report!B12", NUM),
            ("Input kg / person-hour", "کیلو ورودی بر نفرساعت", "Report!B17", NUM),
            ("Person-min / input kg", "نفردقیقه بر کیلو ورودی", "Report!B18", NUM),
            ("Invalid input rows (all)", "ردیف نامعتبر (کل)", "Report!B7", INT),
        ],
        "planning": [
            ("Planned good quantity", "مقدار سالم برنامه", "Report!B11", NUM),
            ("Actual good quantity", "مقدار سالم واقعی", "Report!B12", NUM),
            ("Matched plan attainment", "تحقق برنامه منطبق", "Report!B13", PCT),
            ("Required person-hours", "نفرساعت لازم", "Report!B14", NUM),
            ("Available person-hours", "نفرساعت ظرفیت", "Report!B15", NUM),
            ("Capacity gap (hours)", "شکاف ظرفیت (ساعت)", "Report!B16", NUM),
            ("Avoidable loss rate", "نرخ پرت قابل اجتناب", "Report!B25", PCT),
            ("Waste rate", "درصد ضایعات", "Report!B29", PCT),
        ],
        "quality": [
            ("Passed checks", "کنترل قبول", "Report!B6", INT),
            ("Failed checks", "کنترل رد", "Report!B7", INT),
            ("Unverified checks", "کنترل تأییدنشده", "Report!B8", INT),
            ("Invalid input rows", "ردیف نامعتبر", "Report!B9", INT),
            ("Inspection coverage", "پوشش کنترل", "Report!B11", PCT),
            ("Evaluated conformity", "قبولی کنترل معتبر", "Report!B12", PCT),
            ("Critical unresolved", "موارد بحرانی حل‌نشده", "Report!B13", INT),
            ("Open CAPA", "اقدام اصلاحی باز", "Report!B15", INT),
        ],
        "pnl": [
            ("Net revenue", "درآمد خالص فروش", "Report!B12", NUM),
            ("Cost of goods sold", "بهای کالای فروش‌رفته", "Report!B13", NUM),
            ("Gross profit", "سود ناخالص", "Report!B14", NUM),
            ("Operating profit", "سود عملیاتی", "Report!B18", NUM),
            ("Net profit", "سود خالص", "Report!B23", NUM),
            ("Gross margin", "حاشیه سود ناخالص", "Report!B24", PCT),
            ("Net margin", "حاشیه سود خالص", "Report!B25", PCT),
            ("Completed actual months", "ماه کامل واقعی", "Report!B5", INT),
        ],
        "cost": [
            ("Cost of goods manufactured", "بهای تمام‌شده تولید", "Report!B7", NUM),
            ("Manufacturing cost per unit", "بهای تولید هر واحد", "Report!B8", NUM),
            ("Separate period expenses", "هزینه جداگانه دوره", "Report!B9", NUM),
            ("Price for target margin", "قیمت هدف حاشیه سود", "Report!B11", NUM),
            ("Cost of goods sold", "بهای کالای فروش‌رفته", "Report!B12", NUM),
            ("Contribution per unit", "حاشیه فروش هر واحد", "Report!B14", NUM),
            ("Break-even quantity", "مقدار سربه‌سر", "Report!B15", NUM),
            ("Total material variance", "انحراف کل هزینه مواد", "Report!B19", NUM),
        ],
    }
    if family == "enterprise":
        codes = ("NO_DATA", "INVALID", "UNVERIFIED", "OUTSIDE_LIMIT",
                 "TARGET_MET", "TARGET_MISSED", "WITHIN_LIMIT", "REVIEW_THRESHOLD")
        cards[family] = []
        for code in codes:
            en, fa = statuses[code]
            criterion = tr(en, fa).replace('"', '""')
            count = f'COUNTIF(Scorecard!$H$6:$H$163,"{criterion}")'
            if code == "REVIEW_THRESHOLD":
                missing = tr(*statuses["REVIEW_NO_THRESHOLD"]).replace('"', '""')
                count += f'+COUNTIF(Scorecard!$H$6:$H$163,"{missing}")'
                en, fa = "Threshold missing / review", "حد ناموجود / نیازمند بررسی"
            cards[family].append((en, fa, f'IF(Scorecard!$C$4>0,{count},"")', INT))
    s = workbook.add_worksheet("Dashboard")
    if rtl:
        s.right_to_left()
    s.activate()
    s.hide_gridlines(2)
    s.set_zoom(90)
    s.set_landscape()
    s.set_paper(9)
    s.fit_to_pages(1, 1)
    s.set_margins(0.25, 0.25, 0.35, 0.35)
    s.set_footer("&C&P / &N")
    s.set_column("A:L", 11.5)
    s.set_default_row(18)
    layout=DashboardLayout(s,theme) if theme is not None else None
    if layout:
        layout.configure()
    def fmt(**kw):
        return workbook.add_format({"font_name": font, "font_size": 11, "font_color": color["text"],
                                    "valign": "vcenter", **kw})
    title = fmt(font_size=19, bold=True, bg_color=color["header"], font_color=color["headerText"], align=align)
    meta = fmt(bg_color=color["surface"], align=align, text_wrap=True)
    nav = fmt(bg_color=color["inputFill"], font_color=color["inputText"], bold=True, underline=1, align="center", text_wrap=True)
    section = fmt(bg_color=color["header"], font_color=color["headerText"], bold=True, font_size=12, align=align)
    label = fmt(bg_color=color["surface"], font_size=10, bold=True, text_wrap=True, align="center",
                top=1, top_color=color["border"])
    value_formats = {n: fmt(bg_color=color["background"], font_size=17, bold=True, align="center",
                           num_format=n, bottom=1, bottom_color=color["border"]) for n in (NUM, INT, PCT)}
    warning = fmt(bg_color=color["warningFill"], font_color=color["warning"], text_wrap=True, align=align)
    body = fmt(bg_color=color["surface"], text_wrap=True, align=align)
    metadata = " | ".join(str(x) for x in (year, calendar_label, scope_name(scope,lang), unit_name(unit,lang), currency_name(currency,lang)) if x)
    if layout:
        context=theme["context"]
        metadata=" | ".join(str(x) for x in (context.get("owner"),context.get("product"),
                              context.get("machine"),metadata) if x)
        layout.header(tr(*titles[family]),metadata,title,meta,fmt(bg_color=color["background"]))
    else:
        s.merge_range("A1:L2", tr(*titles[family]), title)
        s.set_row(0, 25); s.set_row(1, 17)
        s.merge_range("A3:L3", metadata, meta); s.set_row(2, 25)
    # Existing sheets retain their exact original names and indices.
    for i, name in enumerate(links[family]):
        first = (i * 12) // len(links[family])
        last = ((i + 1) * 12) // len(links[family]) - 1
        s.merge_range(3, first, 3, last, "", nav)
        s.write_url(3, first, f"internal:'{name}'!A1", nav, tr(*link_names[name]))
    s.set_row(3, 29 if lang != "bilingual" else 42)
    s.merge_range("A6:L6", tr("Key indicators • selected period", "شاخص‌های کلیدی • دوره انتخابی"), section)
    s.set_row(5, 24)
    slots=card_slots(len(cards[family])) if layout else None
    for i, (en, fa, ref, nf) in enumerate(cards[family]):
        row = 6 + (i // 4) * 4
        col = (i % 4) * 3
        if layout:
            cached=158 if family=="enterprise" and i==0 else 0 if nf==INT else "—"
            layout.card(slots[i],tr(en,fa),f'=IFERROR(IF(ISNUMBER({ref}),{ref},"—"),"—")',label,value_formats[nf],cached)
            continue
        s.merge_range(row, col, row + 1, col + 2, tr(en, fa), label)
        s.set_row(row, 18); s.set_row(row + 1, 19 if lang != "bilingual" else 26)
        vf = value_formats[nf]
        s.merge_range(row + 2, col, row + 2, col + 2, "", vf)
        s.set_row(row + 2, 30)
        # Formula-linked display, with explicit missing marker rather than a false zero.
        cached = 158 if family == "enterprise" and i == 0 else 0 if nf == INT else "—"
        s.write_formula(row + 2, col, f'=IFERROR(IF(ISNUMBER({ref}),{ref},"—"),"—")', vf, cached)
    # A short actionable note and a complete chart occupy the remaining report area.
    s.merge_range("A15:L15", tr("Analysis and interpretation", "تحلیل و تفسیر"), section)
    s.set_row(14, 24)
    hints = {
        "production": ("Use Report to select the period and enter the approved optional target. The chart shows all months; missing observations are not zero.",
                       "دوره و هدف اختیاری مصوب را در شیت گزارش انتخاب کنید. نمودار کل سال را نشان می‌دهد؛ داده مفقود صفر نیست."),
        "planning": ("Select period in Report. Attainment requires matched validated records. Capacity is not finite scheduling.",
                     "دوره را در شیت گزارش انتخاب کنید. تحقق برنامه نیازمند رکورد معتبر منطبق است. ظرفیت‌سنجی جای زمان‌بندی محدود نیست."),
        "quality": ("Enter expected checks and evidence in Checks; set as-of date in Report. These counts do not authorize release.",
                    "کنترل مورد انتظار و شواهد را در شیت کنترل‌ها و تاریخ مبنا را در شیت گزارش ثبت کنید. این گزارش مجوز آزادسازی نیست."),
        "pnl": ("Select period in Report; complete every required month. Values use the declared currency and scale.",
                "دوره را در شیت گزارش انتخاب و همه ماه‌های لازم را تکمیل کنید. مبالغ با واحد پول و مقیاس اعلام‌شده‌اند."),
        "cost": ("Complete the blue input cells. Price and break-even are scenarios, not guaranteed outcomes. Review the separate period expenses.",
                 "سلول‌های آبی را تکمیل کنید. قیمت و سربه‌سر سناریو هستند، نه نتیجه تضمینی. هزینه جداگانه دوره را بررسی کنید."),
        "enterprise": ("Month is selected in Scorecard. Counts cover all departments, regardless of table filter. No composite compliance score. Select a KPI in Trend for its chart.",
                       "ماه در شیت کارنامه انتخاب می‌شود. شمارش مربوط به همه واحدهاست و به فیلتر جدول وابسته نیست. امتیاز کلی انطباق ندارد. شاخص نمودار را در شیت روند انتخاب کنید."),
    }
    s.merge_range("A16:L17", tr(*hints[family]), body)
    s.set_row(15, 25); s.set_row(16, 25 if lang != "bilingual" else 34)
    chart = workbook.add_chart({"type": "column"})
    series = []
    if family == "production":
        categories = "=Report!$A$28:$A$39"
        series = [(tr("Actual waste", "ضایعات واقعی"), "=Report!$C$28:$C$39", color["actual"])]
        line = workbook.add_chart({"type": "line"})
        line.add_series({"name": tr("Approved target", "هدف مصوب"), "categories": categories, "values": "=Report!$D$28:$D$39", "line": {"color": color.get("target",color["success"]), "width": 2, "dash_type": "dash"}})
        chart.combine(line)
        chart.set_y_axis({"num_format": "0%", "min": 0})
        chart_title = tr("Monthly waste trend", "روند ماهانه ضایعات")
    elif family == "planning":
        categories = "=Report!$E$37:$E$48"
        series = [(tr("Plan", "برنامه"), "=Report!$F$37:$F$48", color["mutedText"]),
                  (tr("Actual", "واقعی"), "=Report!$G$37:$G$48", color["actual"])]
        chart_title = tr("Annual plan and actual", "برنامه و عملکرد سال")
        chart.set_y_axis({"min": 0})
    elif family == "quality":
        categories = "=Report!$A$6:$A$9"
        series = [(tr("Checks", "کنترل‌ها"), "=Report!$B$6:$B$9", color["actual"])]
        chart_title = tr("Entered inspection outcomes", "نتایج کنترل‌های ثبت‌شده")
        chart.set_y_axis({"min": 0, "num_format": "0"})
    elif family == "pnl":
        categories = "=Report!$A$29:$A$40"
        series = [(tr("Actual", "واقعی"), "=Report!$B$29:$B$40", color["actual"]),
                  (tr("Budget", "بودجه"), "=Report!$C$29:$C$40", color["mutedText"])]
        chart_title = tr("Monthly net profit and loss", "سود و زیان خالص ماهانه")
    elif family == "cost":
        # Chart only comparable cost components and only after the existing readiness gate.
        components = [("Materials", "مواد اولیه", 7), ("Packaging", "ملزومات", 8),
                      ("Labor", "دستمزد", 9), ("Variable overhead", "سربار متغیر", 10),
                      ("Allocated fixed overhead", "سربار ثابت جذب‌شده", 11)]
        for j, (en, fa, rr) in enumerate(components, 40):
            s.write(j, 0, tr(en, fa))
            s.write_formula(j, 1, f'=IF(Report!B6=1,Inputs!B{rr},NA())', value_formats[NUM], "#N/A")
        categories = "=Dashboard!$A$41:$A$45"
        series = [(tr("Eligible cost components", "اجزای هزینه واجد شرایط"), "=Dashboard!$B$41:$B$45", color["actual"])]
        chart_title = tr("Eligible cost components (excluding WIP adjustments)", "اجزای هزینه (بدون تعدیل موجودی در جریان)")
        s.set_row(39, None, None, {"hidden": True})
        for j in range(40, 45):
            s.set_row(j, None, None, {"hidden": True})
        chart.show_hidden_data()
    else:
        # Selected metric uses the original Trend sheet; no mixed KPI units.
        categories = "=Trend!$A$8:$A$19"
        series = [(tr("Actual", "عملکرد"), "=Trend!$B$8:$B$19", color["actual"])]
        line = workbook.add_chart({"type": "line"})
        for name, col, clr, dash in [(tr("Target", "هدف"), "C", color["success"], "solid"),
                                      (tr("Limit", "حد"), "D", color["danger"], "dash")]:
            line.add_series({"name": name, "categories": categories, "values": f"=Trend!${col}$8:${col}$19", "line": {"color": clr, "width": 2, "dash_type": dash}})
        chart.combine(line)
        chart_title = tr("Selected KPI • annual trend (fractions for percent)", "روند سالانه شاخص منتخب (درصد به صورت کسر)")
    for name, values, clr in series:
        chart.add_series({"name": name, "categories": categories, "values": values, "fill": {"color": clr}, "border": {"none": True}})
    polish_chart(chart, lang, color)
    chart.set_title({"name": chart_title, "name_font": {"name": font, "size": 12}})
    chart.set_legend({"position": "bottom", "font": {"name": font, "size": 10}})
    chart.set_x_axis({"num_font": {"name": font, "size": 9}})
    chart.show_blanks_as("gap")
    if layout:
        layout.chart(chart,height=372 if layout.density=="compact" else 436)
    else:
        chart.set_size({"width": 850, "height": 300})
        s.insert_chart("A18", chart, {"x_offset": 4, "y_offset": 4})
    s.merge_range("A34:L35", tr("— means not available or not validated. Enter actual source records in the existing input sheets. Review exceptions and Excel recalculation before use.",
                                 "— یعنی مقدار ناموجود یا تأییدنشده. داده واقعی را در شیت‌های ورودی موجود ثبت کنید. مغایرت‌ها و محاسبات اکسل پیش از استفاده بررسی شوند."), warning)
    s.set_row(33, 23); s.set_row(34, 23)
    s.print_area("A1:L35")
    s.protect()
    return s
