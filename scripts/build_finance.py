"""Native blank managerial finance workbook; no invented tax rates or source values."""
import argparse
import json
from pathlib import Path
import xlsxwriter
from workbook_locale import LocalizedWorkbook, calendar_name, currency_name, unit_name, scope_name, persian_terms
from dashboard_design import dashboard, report_label, polish_chart
from finance_math import PNL_FIELDS
from build_production import calendar_rows
from datetime import date

ROOT=Path(__file__).resolve().parents[1]
NAMES={
"sales":("Gross sales","فروش ناخالص"),"returns":("Returns","برگشت از فروش"),"discounts":("Discounts","تخفیفات"),"cogs":("COGS","بهای کالای فروش‌رفته"),"selling":("Selling expense","هزینه فروش"),"admin":("Administrative expense","هزینه اداری"),"other_operating":("Other operating net","سایر عملیاتی خالص"),"finance":("Finance expense","هزینه مالی"),"other_nonoperating":("Other nonoperating net","سایر غیرعملیاتی خالص"),"tax":("Income tax","مالیات بر درآمد"),
"net_sales":("Net sales","فروش خالص"),"gross_profit":("Gross profit","سود ناخالص"),"operating_profit":("Operating profit","سود عملیاتی"),"pretax_profit":("Profit before tax","سود قبل مالیات"),"net_profit":("Net profit","سود خالص"),"gross_margin":("Gross margin","حاشیه سود ناخالص"),"net_margin":("Net margin","حاشیه سود خالص"),
"opening_wip":("Opening WIP","کار در جریان ابتدا"),"materials":("Eligible direct materials","مواد مستقیم واجد شرایط"),"packaging":("Direct packaging (not included above)","بسته‌بندی مستقیم (جدا از مواد)"),"labor":("Direct labor","دستمزد مستقیم"),"variable_overhead":("Variable manufacturing overhead","سربار متغیر تولید"),"allocated_fixed_overhead":("Allocated fixed overhead","سربار ثابت جذب‌شده"),"closing_wip":("Closing WIP","کار در جریان پایان"),"byproduct_credit":("Approved by-product credit","ارزش مصوب محصول جانبی"),"abnormal_expense":("Abnormal loss expense","هزینه ضایعات غیرعادی"),"unallocated_overhead":("Unallocated fixed overhead","سربار جذب‌نشده"),"completed_qty":("Completed good quantity","مقدار سالم تکمیل‌شده"),"cogm":("Cost of goods manufactured","بهای تمام‌شده تولید"),"unit_cost":("Manufacturing cost per unit","بهای تولید هر واحد"),"period_expense":("Separate period expense","هزینه جداگانه دوره")}
def build(output,kind,lang,calendar,year,currency):
    if kind not in ("pnl","cost") or lang not in ("fa","en","bilingual") or calendar not in ("jalali","gregorian"):
        raise ValueError("unsupported kind/locale/calendar")
    if not currency.strip() or len(currency)>32 or any(ord(c)<32 for c in currency):raise ValueError("declare currency and reporting scale")
    rows=calendar_rows(year,calendar)
    def tr(en,fa):return en if lang=="en" else fa if lang=="fa" else fa+" / "+en
    def label(k):return tr(*NAMES[k])
    tok=json.loads((ROOT/"assets/design-tokens.json").read_text(encoding="utf-8"))["color"]
    with LocalizedWorkbook(str(output),{"strings_to_formulas":False,"strings_to_urls":False},lang=lang,family="finance") as w:
        w.set_calc_mode("auto")
        report=w.add_worksheet("Report")
        data=w.add_worksheet("Inputs")
        cal=w.add_worksheet("Calendar")
        def fmt(**kw):
            return w.add_format({"font_name":"Calibri" if lang=="en" else "Tahoma","font_size":11,"font_color":tok["text"],**kw})
        title=fmt(bg_color=tok["header"],font_color=tok["headerText"],bold=True,font_size=16,valign="vcenter")
        hdr=fmt(bg_color=tok["header"],font_color=tok["headerText"],bold=True,text_wrap=True,valign="vcenter")
        metric_label=report_label(w,lang,tok)
        txt=fmt(text_wrap=True,valign="vcenter")
        inp=fmt(locked=False,bg_color=tok["inputFill"],font_color=tok["inputText"],num_format="#,##0.00;[Red](#,##0.00);0.00")
        input_text=fmt(locked=False,bg_color=tok["inputFill"],font_color=tok["inputText"],num_format="@")
        money=fmt(num_format="#,##0.00;[Red](#,##0.00);0.00")
        pct=fmt(num_format="0.00%;[Red](0.00%);0.00%")
        pct_in=fmt(locked=False,bg_color=tok["inputFill"],font_color=tok["inputText"],num_format="0.00%")
        bad=fmt(bg_color=tok["dangerFill"],font_color=tok["danger"],text_wrap=True)
        good=fmt(bg_color=tok["successFill"],font_color=tok["success"],text_wrap=True)
        df=fmt(num_format="yyyy-mm-dd")
        for s in (report,data,cal):
            if lang!="en":s.right_to_left()
            s.hide_gridlines(2);s.set_zoom(100);s.set_landscape();s.set_paper(9);s.fit_to_pages(1,0);s.set_footer("&C&P / &N")
        months_en=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
        months_fa=["ژانویه","فوریه","مارس","آوریل","مه","ژوئن","ژوئیه","اوت","سپتامبر","اکتبر","نوامبر","دسامبر"]
        cal.write_row(0,0,[tr("Month","ماه"),tr("First Gregorian day","ابتدای میلادی"),tr("Last Gregorian day","انتهای میلادی"),tr("First Jalali day","ابتدای شمسی"),tr("Last Jalali day","انتهای شمسی")],hdr)
        cal.set_column("A:E",25);cal.set_row(0,42);cal.freeze_panes(1,0)
        monthnames=[]
        for m in range(1,13):
            rr=[r for r in rows if (int(r["JalaliMonth"]) if calendar=="jalali" else date.fromisoformat(r["GregorianDate"]).month)==m]
            en,fa=(rr[0]["MonthEn"],rr[0]["MonthFa"]) if calendar=="jalali" else (months_en[m-1],months_fa[m-1])
            monthnames.append(tr(en,fa));cal.write(m,0,monthnames[-1]);cal.write_datetime(m,1,date.fromisoformat(rr[0]["GregorianDate"]),df);cal.write_datetime(m,2,date.fromisoformat(rr[-1]["GregorianDate"]),df);cal.write_string(m,3,rr[0]["JalaliDate"]);cal.write_string(m,4,rr[-1]["JalaliDate"])
        def header(s,t,end):
            s.merge_range(0,0,0,end,t,title);s.set_row(0,34)
            s.merge_range(1,0,1,end,tr("Year / currency and scale","سال / واحد پول و مقیاس")+f": {year} | {currency_name(currency,lang)} | "+calendar_name(calendar,lang),txt);s.set_row(1,28)
        if kind=="pnl":
            header(report,tr("Management profit and loss","گزارش مدیریتی سود و زیان"),10)
            header(data,tr("Monthly finance inputs","ورودی ماهانه مالی"),13)
            data.merge_range("A3:N4",tr("One row per month per scenario. Enter all ten amounts (explicit zeros allowed). Signed net other income/expense and tax; all other inputs nonnegative. Enter actual COGS, not manufactured cost.","هر ردیف یک ماه و سناریو. هر ده مبلغ را وارد کنید؛ صفر صریح مجاز است. سایر درآمد/هزینه خالص و مالیات علامت‌دار؛ بقیه غیرمنفی. بهای فروش‌رفته وارد شود نه بهای تولید."),txt)
            data.set_row(2,35);data.set_row(3,35)
            cols=[tr("Month","ماه"),tr("Scenario","سناریو")]+[label(k) for k in PNL_FIELDS]+[tr("Status","وضعیت"),label("net_profit")]
            data.add_table("A5:N29",{"name":"tblMonthlyFinance","style":"Table Style Medium 2","columns":[{"header":x,"header_format":hdr} for x in cols]})
            data.set_column("A:B",23);data.set_column("C:L",22);data.set_column("M:N",22);data.set_row(4,48);data.freeze_panes(5,2)
            actual,budget=tr("Actual","واقعی"),tr("Budget","بودجه")
            valid,invalid=tr("Complete","کامل"),tr("Invalid","نامعتبر")
            def q(x):return '"'+x.replace('"','""')+'"'
            for i in range(24):
                r=5+i;x=r+1
                data.write(r,0,i%12+1);data.write(r,1,actual if i<12 else budget)
                for j in range(2,12):
                    data.write_blank(r,j,None,inp)
                    if PNL_FIELDS[j-2] not in ("other_operating","other_nonoperating","tax"):
                        data.data_validation(r,j,r,j,{"validate":"decimal","criteria":">=","value":0})
                ok=f'AND(COUNT(C{x}:L{x})=10,MIN(C{x}:H{x},J{x})>=0)'
                data.write_formula(r,12,f'=IFERROR(IF(COUNTA(C{x}:L{x})=0,"",IF({ok},{q(valid)},{q(invalid)})),{q(invalid)})',txt,"")
                data.write_formula(r,13,f'=IF(M{x}={q(valid)},C{x}-D{x}-E{x}-F{x}-G{x}-H{x}+I{x}-J{x}+K{x}-L{x},"")',money,"")
            data.conditional_format("A6:N29",{"type":"formula","criteria":f'=$M6={q(invalid)}',"format":bad})
            report.set_column("A:A",38 if lang=="bilingual" else 32);report.set_column("B:D",18);report.set_column("E:K",12);report.set_zoom(90)
            report.write("A3",tr("Period 0=year, 1–12=month, 13–16=quarter","دوره ۰=سال، ۱–۱۲=ماه، ۱۳–۱۶=فصل"),hdr);report.set_row(2,45)
            report.write_number("B3",0,inp);report.data_validation("B3",{"validate":"integer","criteria":"between","minimum":0,"maximum":16})
            report.write_formula("C3",'=IFERROR(IF(AND(ISNUMBER(B3),B3=INT(B3),B3>=0,B3<=16),IF(B3=0,1,IF(B3<=12,B3,(B3-13)*3+1)),99),99)',None,1)
            report.write_formula("D3",'=IF(C3=99,0,IF(B3=0,12,IF(B3<=12,B3,(B3-13)*3+3)))',None,12)
            report.write("A4",tr("Expected months","ماه مورد انتظار"),hdr);report.write_formula("B4",'=IF(C3=99,0,D3-C3+1)',None,12)
            report.write("A5",tr("Completed actual months","ماه کامل واقعی"),hdr);report.write_formula("B5",f'=COUNTIFS(Inputs!$A$6:$A$17,">="&C3,Inputs!$A$6:$A$17,"<="&D3,Inputs!$M$6:$M$17,{q(valid)})',None,0)
            report.write("A6",tr("Completed budget months","ماه کامل بودجه"),hdr);report.write_formula("B6",f'=COUNTIFS(Inputs!$A$18:$A$29,">="&C3,Inputs!$A$18:$A$29,"<="&D3,Inputs!$M$18:$M$29,{q(valid)})',None,0)
            report.merge_range("E3:K5",tr("A selected period is reported only when every month is complete. Negative profit is a loss. This is a management report, not a statutory statement.","دوره انتخابی فقط با تکمیل همه ماه‌ها گزارش می‌شود. سود منفی یعنی زیان. گزارش مدیریتی است نه صورت مالی رسمی."),txt)
            report.write_row("A8",[tr("Account / KPI","حساب / شاخص"),actual,budget,tr("Favorable variance","انحراف مطلوب")],hdr);report.set_row(7,42)
            order=["sales","returns","discounts","net_sales","cogs","gross_profit","selling","admin","other_operating","operating_profit","finance","other_nonoperating","pretax_profit","tax","net_profit","gross_margin","net_margin"]
            pos={k:9+i for i,k in enumerate(order)}
            from xlsxwriter.utility import xl_col_to_name
            for k in order:
                r=pos[k];report.write(f"A{r}",label(k),metric_label if k not in PNL_FIELDS else txt)
                for j,c in enumerate(("B","C")):
                    ready=f'AND($B$4>0,$B${5+j}=$B$4)'
                    if k in PNL_FIELDS:
                        dc=xl_col_to_name(2+PNL_FIELDS.index(k));lo,hi=(6,17) if j==0 else (18,29)
                        f=f'SUMIFS(Inputs!${dc}${lo}:${dc}${hi},Inputs!$A${lo}:$A${hi},">="&$C$3,Inputs!$A${lo}:$A${hi},"<="&$D$3)'
                    else:
                        ref=lambda a:c+str(pos[a])
                        f={"net_sales":f'{ref("sales")}-{ref("returns")}-{ref("discounts")}','gross_profit':f'{ref("net_sales")}-{ref("cogs")}','operating_profit':f'{ref("gross_profit")}-{ref("selling")}-{ref("admin")}+{ref("other_operating")}','pretax_profit':f'{ref("operating_profit")}-{ref("finance")}+{ref("other_nonoperating")}','net_profit':f'{ref("pretax_profit")}-{ref("tax")}','gross_margin':f'IF({ref("net_sales")}>0,{ref("gross_profit")}/{ref("net_sales")},"")','net_margin':f'IF({ref("net_sales")}>0,{ref("net_profit")}/{ref("net_sales")},"")'}[k]
                    report.write_formula(f"{c}{r}",f'=IF({ready},{f},"")',pct if k.endswith("margin") else money,"")
                diff=f'C{r}-B{r}' if k in ("returns","discounts","cogs","selling","admin","finance","tax") else f'B{r}-C{r}'
                report.write_formula(f"D{r}",f'=IF(COUNT(B{r}:C{r})=2,{diff},"")',pct if k.endswith("margin") else money,"")
            report.conditional_format("D9:D25",{"type":"formula","criteria":"=AND(ISNUMBER(D9),D9<0)","format":bad})
            report.conditional_format("D9:D25",{"type":"formula","criteria":"=AND(ISNUMBER(D9),D9>0)","format":good})
            report.write_row("A28",[tr("Month","ماه"),actual,budget],hdr)
            for i in range(12):
                r=29+i;report.write(f"A{r}",monthnames[i])
                for col,source in (("B",6+i),("C",18+i)):
                    report.write_formula(f"{col}{r}",f'=IF(Inputs!M{source}={q(valid)},Inputs!N{source},NA())',money,"#N/A")
            chart=w.add_chart({"type":"column"})
            for c,name,color in (("B",actual,tok["actual"]),("C",budget,tok["mutedText"])):
                chart.add_series({"name":name,"categories":"=Report!$A$29:$A$40","values":f'=Report!${c}$29:${c}$40',"fill":{"color":color},"border":{"none":True}})
            chart.set_title({"name":tr("Monthly net profit / loss","سود و زیان خالص ماهانه")});chart.set_legend({"position":"bottom"});chart.set_size({"width":600,"height":340});polish_chart(chart,lang,tok);report.insert_chart("E8",chart);report.freeze_panes(8,0);report.print_area("A1:K40")
        else:
            header(report,tr("Manufacturing cost and pricing","بهای تمام‌شده تولید و قیمت‌گذاری"),5)
            header(data,tr("Single job or process boundary","ورودی یک سفارش یا مرز فرآیند"),3)
            data.set_column("A:A",54);data.set_column("B:B",27);data.set_column("C:D",25)
            data.merge_range("A3:D4",tr("One product, unit and completed job/period. Eligible amounts exclude abnormal losses and unallocated overhead. Enter explicit zeros. Do not reuse production cost as COGS.","یک محصول، واحد و سفارش/دوره تکمیل‌شده؛ مبالغ واجد شرایط بدون ضایعات غیرعادی و سربار جذب‌نشده. صفر را صریح ثبت کنید. بهای تولید را جای بهای فروش‌رفته نگذارید."),txt);data.set_row(2,35);data.set_row(3,35)
            fields=["opening_wip","materials","packaging","labor","variable_overhead","allocated_fixed_overhead","closing_wip","byproduct_credit","abnormal_expense","unallocated_overhead","completed_qty"]
            data.write_row("A5",[tr("Input","ورودی"),tr("Amount / quantity","مبلغ / مقدار")],hdr)
            for r,k in enumerate(fields,6):
                data.write(f"A{r}",label(k),txt);data.set_row(r-1,31);data.write_blank(f"B{r}",None,inp);data.data_validation(f"B{r}",{"validate":"decimal","criteria":">=","value":0})
            extras=[(18,tr("Product / batch ID","شناسه محصول / بچ")),(19,tr("Quantity unit (kg, piece...)","واحد مقدار (کیلو، عدد...)")),(20,tr("Target gross margin (optional)","حاشیه سود ناخالص هدف (اختیاری)")),(21,tr("Opening finished goods value","ارزش محصول ساخته‌شده ابتدا")),(22,tr("Purchased finished goods value","ارزش خرید محصول ساخته‌شده")),(23,tr("Closing finished goods value","ارزش محصول ساخته‌شده پایان")),(25,tr("Fixed cost for break-even","هزینه ثابت برای سربه‌سر")),(26,tr("Net sale price per unit","قیمت فروش خالص هر واحد")),(27,tr("Variable cost per unit","هزینه متغیر هر واحد")),(29,tr("Actual material quantity","مقدار واقعی مواد")),(30,tr("Actual material rate","نرخ واقعی مواد")),(31,tr("Standard quantity for actual output","مقدار استاندارد برای تولید واقعی")),(32,tr("Standard material rate","نرخ استاندارد مواد"))]
            for r,name in extras:
                data.write(f"A{r}",name,txt);data.set_row(r-1,31);data.write_blank(f"B{r}",None,input_text if r in (18,19) else pct_in if r==20 else inp)
                if r not in (18,19):data.data_validation(f"B{r}",{"validate":"decimal","criteria":"between","minimum":0,"maximum":1} if r==20 else {"validate":"decimal","criteria":">=","value":0})
            report.set_column("A:A",40);report.set_column("B:B",23);report.set_column("C:F",17);report.set_zoom(90)
            report.merge_range("A3:F4",tr("Review normal capacity allocation and cost flow before use. Optional analyses remain blank until inputs are complete. No statutory statement or tax calculation.","تسهیم ظرفیت نرمال و گردش هزینه را بررسی کنید. محاسبات اختیاری تا تکمیل ورودی خالی می‌مانند. صورت مالی رسمی یا محاسبه مالیات نیست."),txt)
            ready='AND(COUNT(Inputs!B6:B16)=11,MIN(Inputs!B6:B16)>=0,ISTEXT(Inputs!B18),LEN(TRIM(Inputs!B18))>0,ISTEXT(Inputs!B19),LEN(TRIM(Inputs!B19))>0,SUM(Inputs!B6:B11)>=SUM(Inputs!B12:B13))'
            report.write("A6",tr("Input check","کنترل ورودی"),hdr);report.write_formula("B6",f'=IFERROR(IF({ready},1,0),0)',None,0)
            report.write_formula("C6",'=IF(B6=1,"'+tr("Ready","آماده")+'","'+tr("Incomplete / invalid","ناقص / نامعتبر")+'")',txt,tr("Incomplete / invalid","ناقص / نامعتبر"))
            results=[
                (7,label("cogm"),'IF(B6=1,SUM(Inputs!B6:B11)-SUM(Inputs!B12:B13),"")'),
                (8,label("unit_cost"),'IF(AND(B6=1,Inputs!B16>0),B7/Inputs!B16,"")'),
                (9,label("period_expense"),'IF(B6=1,SUM(Inputs!B14:B15),"")'),
                (11,tr("Price for target gross margin","قیمت هدف حاشیه سود ناخالص"),'IF(AND(ISNUMBER(B8),ISNUMBER(Inputs!B20),Inputs!B20>=0,Inputs!B20<1),B8/(1-Inputs!B20),"")'),
                (12,label("cogs"),'IF(AND(B6=1,COUNT(Inputs!B21:B23)=3,MIN(Inputs!B21:B23)>=0,Inputs!B21+B7+Inputs!B22>=Inputs!B23),Inputs!B21+B7+Inputs!B22-Inputs!B23,"")'),
                (14,tr("Contribution per unit","حاشیه فروش هر واحد"),'IF(AND(COUNT(Inputs!B25:B27)=3,MIN(Inputs!B25:B27)>=0),Inputs!B26-Inputs!B27,"")'),
                (15,tr("Break-even quantity (continuous)","مقدار سربه‌سر (پیوسته)"),'IF(AND(ISNUMBER(B14),B14>0),Inputs!B25/B14,"")'),
                (17,tr("Material price variance (+ unfavorable)","انحراف نرخ مواد (+ نامطلوب)"),'IF(AND(COUNT(Inputs!B29:B32)=4,MIN(Inputs!B29:B32)>=0),Inputs!B29*(Inputs!B30-Inputs!B32),"")'),
                (18,tr("Material usage variance (+ unfavorable)","انحراف مصرف مواد (+ نامطلوب)"),'IF(AND(COUNT(Inputs!B29:B32)=4,MIN(Inputs!B29:B32)>=0),Inputs!B32*(Inputs!B29-Inputs!B31),"")'),
                (19,tr("Total material cost variance","انحراف کل هزینه مواد"),'IF(COUNT(B17:B18)=2,B17+B18,"")')]
            for r,name,f in results:
                report.write(f"A{r}",name,metric_label);report.set_row(r-1,26 if lang!="bilingual" else 36);report.write_formula(f"B{r}",f'=IFERROR({f},"")',money,"")
            report.merge_range("A21:F22",tr("COGS bridge only for the same reconciled product/period inventory scope. Cost-plus pricing is a scenario, not a guaranteed profit. Round break-even up for discrete units.","پل بهای فروش‌رفته فقط برای موجودی تطبیق‌شده همان محصول/دوره. قیمت‌گذاری سناریو است نه تضمین سود. سربه‌سر واحد گسسته رو به بالا گرد شود."),txt)
            data.freeze_panes(5,0);report.freeze_panes(6,0);report.print_area("A1:F22")
        data.protect()
        report.protect()
        dashboard(w,lang,kind,year,calendar,tok,currency=currency)
    return Path(output)
if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("output",type=Path);p.add_argument("--kind",choices=("pnl","cost"),required=True);p.add_argument("--lang",choices=("fa","en","bilingual"),default="fa");p.add_argument("--calendar",choices=("jalali","gregorian"),default="jalali");p.add_argument("--year",type=int,required=True);p.add_argument("--currency",required=True,help="Currency and scale, e.g. IRR or million IRR")
    a=p.parse_args()
    if a.output.suffix.lower()!=".xlsx" or a.output.exists():p.error("choose a new .xlsx output")
    build(a.output,a.kind,a.lang,a.calendar,a.year,a.currency);print(a.output)
