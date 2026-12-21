"""Create a blank editable production report; Python 3.10+, XlsxWriter, Node 20+.
Native Excel calculated table columns support adding raw records without rebuilding.
Initial rows are a starting size, not a reporting limit. Excel table expansion and
calculated-column autofill must be enabled or rows must be added as table rows.
No macros, external links, invented targets or compliance decisions.
"""
import argparse
import csv
import io
import json
import subprocess
from datetime import date
from pathlib import Path
import xlsxwriter
from workbook_locale import translate_formula
from workbook_locale import LocalizedWorkbook, calendar_name, currency_name, unit_name, scope_name, persian_terms
from dashboard_design import dashboard, report_label, polish_chart
from theme_engine import resolve as resolve_theme
from format_engine import NativeStyles, fit_column, fit_row

ROOT=Path(__file__).resolve().parents[1]
LABELS={
"report":("Report","گزارش"),"data":("Data","داده"),"calendar":("Calendar","تقویم"),
"title":("Production management report","گزارش مدیریت تولید"),
"period":("Period: 0=year, 1–12=month, 13–16=quarter","دوره: ۰=سال، ۱–۱۲=ماه، ۱۳–۱۶=فصل"),
"year":("Reporting year","سال گزارش"),"target":("Approved internal waste target (optional)","هدف داخلی مصوب ضایعات (اختیاری)"),
"entry":("Enter data only in blue columns; do not overwrite calculated columns.","فقط ستون‌های آبی را تکمیل کنید؛ ستون محاسباتی را تغییر ندهید."),
"dates":("Enter dates as text exactly as in Calendar. No external refresh required.","تاریخ را به صورت متن مطابق تقویم وارد کنید؛ نیاز به دریافت بیرونی نیست."),
"scope":("One row per unique completed system boundary; kg and effective person-hours.","هر ردیف یک مرز یکتای فرآیند؛ کیلوگرم و نفرساعت مؤثر."),
"capacity":("Add records as Excel table rows; enter only the raw columns.","رکورد جدید را در جدول اکسل اضافه کنید؛ فقط ستون‌های ورودی را تکمیل کنید."),
"id":("Boundary ID","شناسه مرز"),"date":("Input date","تاریخ ورودی"),
"opening":("Opening WIP kg","موجودی ابتدا کیلوگرم"),"input":("Input kg","ورودی کیلوگرم"),
"good":("Good output kg","خروجی سالم کیلوگرم"),"waste":("Waste kg","ضایعات کیلوگرم"),
"other":("Other output kg","سایر خروجی کیلوگرم"),"closing":("Closing WIP kg","موجودی پایان کیلوگرم"),
"labor":("Labor hours","نفرساعت"),"native":("Gregorian date","تاریخ میلادی"),
"month":("Month number","شماره ماه"),"status":("Row status","وضعیت ردیف"),"balance":("Balance variance kg","مغایرت تراز کیلوگرم"),
"ok":("Valid","معتبر"),"bad":("Invalid","نامعتبر"),"allbad":("Invalid rows (whole input)","ردیف نامعتبر (کل ورودی)"),
"accepted":("Valid rows in period","ردیف معتبر دوره"),"rate":("Waste rate","درصد ضایعات"),
"yield":("Good output yield","بازده خروجی سالم"),"productivity":("Input kg/person-hour","کیلو ورودی بر نفرساعت"),
"minutes":("Person-minutes/input kg","نفردقیقه بر کیلو ورودی"),
"warning":("Blank rate means no valid positive denominator. Invalid rows excluded; investigate all.","نرخ خالی یعنی مخرج معتبر مثبت نیست. ردیف نامعتبر حذف محاسباتی شده؛ بررسی شود."),
"monthly":("Annual monthly trend","روند ماهانه سال"),"monthlabel":("Month","ماه"),
"count":("Valid records","تعداد رکورد معتبر"),"no_target":("Target is internal only, not a legal or food-safety limit.","هدف صرفاً داخلی است، نه حد قانونی یا ایمنی غذا."),
"targetstatus":("Target comparison","مقایسه هدف"),"within":("At/below target","در حد هدف یا کمتر"),
"above":("Above target","بالاتر از هدف"),"unknown":("Not evaluated","ارزیابی نشده"),
"absbalance":("Absolute row balance sum kg","مجموع قدرمطلق مغایرت کیلوگرم"),
"note":("No automatic lot release. Review every exception and verify in target Excel.","آزادسازی خودکار ندارد؛ استثناها و عملکرد را در اکسل هدف بررسی کنید.")
}
def label(key,lang):
    en,fa=LABELS[key]
    return fa if lang=="fa" else en if lang=="en" else fa+" / "+en

def calendar_rows(year,calendar):
    node=ROOT/"scripts/calendar.mjs"
    def convert(d):
        return subprocess.check_output(["node",str(node),"j2g",d],text=True,encoding="utf-8").strip()
    if calendar=="jalali":
        start=convert(f"{year}/01/01")
        end=date.fromordinal(date.fromisoformat(convert(f"{year+1}/01/01")).toordinal()-1).isoformat()
    else:
        start,end=f"{year}-01-01",f"{year}-12-31"
    raw=subprocess.check_output(["node",str(ROOT/"scripts/date_dimension.mjs"),start,end],encoding="utf-8-sig",text=True)
    return list(csv.DictReader(io.StringIO(raw)))

def build(output,lang="fa",calendar="jalali",year=1405,capacity=2,*,design_request=None):
    if lang not in ("fa","en","bilingual") or calendar not in ("jalali","gregorian"):
        raise ValueError("Unsupported locale/calendar")
    if not 1<=capacity<=10000: raise ValueError("capacity must be 1..10000")
    # Microsoft recommends multiple initial table rows for row-context formulas.
    capacity=max(2,capacity)
    rows=calendar_rows(year,calendar)
    if not 365<=len(rows)<=366: raise ValueError("calendar range incomplete")
    l=lambda k:label(k,lang)
    token=json.loads((ROOT/"assets/design-tokens.json").read_text(encoding="utf-8"))["color"]
    theme=None
    if design_request is not None:
        request={"archetype":"production","locale":lang,**design_request}
        if request["locale"]!=lang:raise ValueError("Design locale must match workbook language")
        theme=resolve_theme(request)
        token=theme["color"]
    with LocalizedWorkbook(str(output),{"strings_to_formulas":False,"strings_to_urls":False},lang=lang,family="production") as w:
        w.set_calc_mode("auto")
        report=w.add_worksheet("Report"); data=w.add_worksheet("Data"); cal=w.add_worksheet("Calendar")
        font="Tahoma" if lang!="en" else "Calibri"
        def fmt(**kw): return w.add_format({"font_name":font,"font_size":11,"font_color":token["text"],**kw})
        title=fmt(bg_color=token["header"],font_color=token["headerText"],font_size=16,bold=True,valign="vcenter")
        header=fmt(bg_color=token["header"],font_color=token["headerText"],bold=True,text_wrap=True,valign="vcenter")
        metric_label=report_label(w,lang,token)
        note=fmt(text_wrap=True,valign="vcenter",font_color=token["mutedText"])
        inp=fmt(bg_color=token["inputFill"],font_color=token["inputText"],num_format="#,##0.000",valign="vcenter")
        txt=fmt(bg_color=token["inputFill"],font_color=token["inputText"],num_format="@",valign="vcenter")
        num=fmt(num_format="#,##0.000",valign="vcenter")
        pct=fmt(num_format="0.00%")
        datefmt=fmt(num_format="yyyy-mm-dd")
        integer=fmt(num_format="0")
        periodfmt=fmt(bg_color=token["inputFill"],font_color=token["inputText"],num_format="0")
        targetfmt=fmt(bg_color=token["inputFill"],font_color=token["inputText"],num_format="0.00%")
        failfmt=fmt(bg_color=token["dangerFill"],font_color=token["danger"])
        passfmt=fmt(bg_color=token["successFill"],font_color=token["success"])
        styles=NativeStyles(w,theme) if theme is not None else None
        if styles is not None:
            title=styles.get("title");header=styles.get("header")
            metric_label=styles.get("label");note=styles.get("note")
            inp=styles.get("input","mass");txt=styles.get("input","text")
            num=styles.get("calculated","mass");pct=styles.get("calculated","percent")
            datefmt=styles.get("calculated","date");integer=styles.get("calculated","integer")
            periodfmt=styles.get("input","integer");targetfmt=styles.get("input","percent")
            failfmt=styles.get("danger");passfmt=styles.get("success")
        for sheet in (report,data,cal):
            if lang!="en": sheet.right_to_left()
            sheet.hide_gridlines(2);sheet.set_zoom(100)
            sheet.set_landscape();sheet.set_paper(9);sheet.fit_to_pages(1,0)
            sheet.set_footer("&C&P / &N")
        cal_headers=[("Date key","کلید تاریخ"),("Gregorian date","تاریخ میلادی"),("Jalali date","تاریخ شمسی"),("Month","ماه"),("Persian month","ماه شمسی فارسی"),("English month","ماه شمسی انگلیسی")]
        cal.write_row(0,0,[fa if lang=="fa" else en if lang=="en" else fa+" / "+en for en,fa in cal_headers],header)
        cal.set_column("A:C",25 if lang=="bilingual" else 18);cal.set_column("D:F",24 if lang=="bilingual" else 18);cal.set_row(0,36);cal.freeze_panes(1,0)
        for i,r in enumerate(rows,1):
            g=date.fromisoformat(r["GregorianDate"])
            key=r["JalaliDate"] if calendar=="jalali" else r["GregorianDate"]
            month=int(r["JalaliMonth"]) if calendar=="jalali" else g.month
            cal.write_string(i,0,key)
            cal.write_datetime(i,1,g,datefmt)
            cal.write_string(i,2,r["JalaliDate"])
            cal.write_number(i,3,month)
            if lang!="en":cal.write_string(i,4,r["MonthFa"])
            if lang!="fa":cal.write_string(i,5,r["MonthEn"])
        if lang=="fa":cal.set_column("F:F",18,None,{"hidden":True})
        elif lang=="en":cal.set_column("E:E",18,None,{"hidden":True})
        lastcal=len(rows)+1
        keys=f"Calendar!$A$2:$A${lastcal}"
        gdates=f"Calendar!$B$2:$B${lastcal}"
        months=f"Calendar!$D$2:$D${lastcal}"
        data.merge_range("A1:N1",l("title"),title);data.set_row(0,32)
        data.merge_range("A2:N2",l("entry"),note);data.set_row(1,34)
        data.merge_range("A3:N3",l("dates")+" "+(("سال/ماه/روز" if calendar=="jalali" else "سال-ماه-روز") if lang=="fa" else ("YYYY/MM/DD" if calendar=="jalali" else "YYYY-MM-DD")),note);data.set_row(2,34)
        data.merge_range("A4:N4",l("scope")+" | "+l("capacity"),note);data.set_row(3,34)
        cols=["id","date","opening","input","good","waste","other","closing","labor","native","month","status","balance","absbalance"]
        names=[l(k) for k in cols]
        data.set_row(4,44 if lang=="bilingual" else 32)
        # Native calculated columns, not a fixed set of independent cell formulas.
        # The same structured references apply to every added Excel Table row.
        def ref(k):return f"tblProduction[{names[cols.index(k)]}]"
        def rowref(k):return f"[[#This Row],[{names[cols.index(k)]}]]"
        def rowrange(first,last):return f"[[#This Row],[{names[cols.index(first)]}]:[{names[cols.index(last)]}]]"
        ok=l("ok");bad=l("bad")
        def q(s):return '"'+s.replace('"','""')+'"'
        rawdate=rowref("date");ident=rowref("id")
        normalized=rawdate
        for digits in ("۰۱۲۳۴۵۶۷۸۹","٠١٢٣٤٥٦٧٨٩"):
            for digit,ascii_digit in zip(digits,"0123456789"):
                normalized=f'SUBSTITUTE({normalized},"{digit}","{ascii_digit}")'
        match=f"MATCH({normalized},{keys},0)"
        exact=f'AND(ISTEXT({rawdate}),{normalized}=INDEX({keys},{match}))'
        numeric=rowrange("opening","labor")
        valid=f'AND(ISTEXT({ident}),{ident}<>"",{ident}=TRIM({ident}),ISNUMBER({rowref("native")}),COUNT({numeric})=7,MIN({numeric})>=0,SUMPRODUCT(--({ref("id")}={ident}))=1)'
        balance=f'{rowref("opening")}+{rowref("input")}-{rowref("good")}-{rowref("waste")}-{rowref("other")}-{rowref("closing")}'
        formulas={
            "native":f'=IFERROR(IF({exact},INDEX({gdates},{match}),""),"")',
            "month":f'=IFERROR(IF({exact},INDEX({months},{match}),""),"")',
            "status":f'=IFERROR(IF(COUNTA({rowrange("id","labor")})=0,"",IF({valid},{q(ok)},{q(bad)})),{q(bad)})',
            "balance":f'=IF({rowref("status")}={q(ok)},{balance},"")',
            "absbalance":f'=IF(ISNUMBER({rowref("balance")}),ABS({rowref("balance")}),"")',
        }
        column_formats=[txt,txt,inp,inp,inp,inp,inp,inp,inp,datefmt,integer,styles.get("calculated") if styles else None,num,num]
        specs=[]
        fits=[]
        for i,k in enumerate(cols):
            width=24 if k in ("id","date","status","absbalance") else (20 if lang=="bilingual" else 15)
            if styles:
                kind="identifier" if k=="id" else "date" if k in ("date","native") else "status" if k=="status" else "integer" if k=="month" else "number"
                samples=["1405/12/29"] if kind=="date" else [ok,bad] if kind=="status" else []
                fit=fit_column(names[i],samples,kind=kind,density=styles.density,
                               font_pt=styles.body_pt,header_pt=styles.header_pt)
                fits.append(fit)
                width=fit.width
            data.set_column(i,i,width,column_formats[i])
            spec={"header":names[i],"header_format":header}
            if column_formats[i] is not None:spec["format"]=column_formats[i]
            if k in formulas:spec["formula"]=translate_formula(formulas[k],lang,"production")
            specs.append(spec)
        if styles:
            data.set_row(4,max(f.header_height for f in fits))
            data.set_default_row(20 if styles.density=="compact" else 24)
        data.add_table(4,0,4+capacity,13,{"name":"tblProduction","style":None if styles else "Table Style Medium 2","columns":specs})
        data.freeze_panes(5,2);data.repeat_rows(4)
        # Explicit initial formula caches: missing results display as blank, not zero.
        for r in range(5,5+capacity):
            for c,k in enumerate(cols):
                if k in formulas:
                    data.write_formula(r,c,formulas[k],column_formats[c],"")
                else:
                    data.write_blank(r,c,None,column_formats[c])
        # Validation applies to future rows too. Format only the status column to
        # avoid conditional formatting millions of unrelated cells.
        data.data_validation(5,2,1048575,8,{"validate":"decimal","criteria":">=","value":0,"error_title":bad,"error_message":l("scope")[:200]})
        data.conditional_format(5,11,1048575,11,{"type":"formula","criteria":f'=$L6={q(bad)}',"format":failfmt})
        # Report ranges follow the native table as its row count grows.
        report.set_column("A:A",38 if lang=="bilingual" else 32);report.set_column("B:B",20);report.set_column("C:D",12);report.set_column("E:J",12);report.set_zoom(90)
        report.merge_range("A1:J1",l("title"),title);report.set_row(0,34)
        report.write("A2",l("year"),metric_label);report.write_number("B2",year,integer)
        report.merge_range("A3:A4",l("period"),metric_label);report.set_row(2,25);report.set_row(3,25)
        report.write_number("B3",0,periodfmt);report.data_validation("B3",{"validate":"integer","criteria":"between","minimum":0,"maximum":16})
        report.write("A5",l("target"),metric_label);report.set_row(4,42 if lang=="bilingual" else 32)
        report.write_blank("B5",None,targetfmt);report.data_validation("B5",{"validate":"decimal","criteria":"between","minimum":0,"maximum":1})
        report.write_formula("C3",'=IFERROR(IF(AND(ISNUMBER(B3),B3=INT(B3),B3>=0,B3<=16),IF(B3=0,1,IF(B3<=12,B3,(B3-13)*3+1)),99),99)',integer,1)
        report.write_formula("D3",'=IF(C3=99,0,IF(B3=0,12,IF(B3<=12,B3,(B3-13)*3+3)))',integer,12)
        report.write("C2","From month" if lang=="en" else "از ماه" if lang=="fa" else "از ماه / From")
        report.write("D2","To month" if lang=="en" else "تا ماه" if lang=="fa" else "تا ماه / To")
        report.merge_range("E2:J3","",note)
        invalid_period="Invalid period selection" if lang=="en" else "دوره انتخابی نامعتبر است" if lang=="fa" else "دوره نامعتبر / Invalid period"
        report.write_formula("E2",f'=IF(C3=99,{q(invalid_period)},"")',failfmt,"")
        filterargs=f'{ref("status")},{q(ok)},{ref("month")},">="&$C$3,{ref("month")},"<="&$D$3'
        report.write("A7",l("allbad"),metric_label)
        report.write_formula("B7",f'=COUNTIF({ref("status")},{q(bad)})',integer,0)
        report.conditional_format("B7",{"type":"cell","criteria":">","value":0,"format":failfmt})
        report.write("A8",l("accepted"),metric_label);report.write_formula("B8",f'=COUNTIFS({filterargs})',integer,0)
        for row,k in [(9,"input"),(10,"good"),(11,"waste"),(12,"labor"),(13,"balance"),(14,"absbalance")]:
            report.write(f"A{row}",l(k),metric_label);report.write_formula(f"B{row}",f'=IF($B$8=0,"",SUMIFS({ref(k)},{filterargs}))',num,"")
        for row,k,f in [(15,"rate",'=IF(B9>0,B11/B9,"")'),(16,"yield",'=IF(B9>0,B10/B9,"")'),(17,"productivity",'=IF(AND(ISNUMBER(B12),B12>0),B9/B12,"")'),(18,"minutes",'=IF(B9>0,B12*60/B9,"")')]:
            # Excel compares text blanks differently from empty cells; require numeric positive denominators.
            f=f.replace("IF(B9>0,","IF(AND(ISNUMBER(B9),B9>0),")
            report.write(f"A{row}",l(k),metric_label);report.write_formula(f"B{row}",f,pct if row in (15,16) else num,"")
        report.write("A19",l("targetstatus"),metric_label)
        report.write_formula("B19",f'=IF(AND(B7=0,ISNUMBER(B5),B5>=0,B5<=1,ISNUMBER(B15)),IF(B15<=B5,{q(l("within"))},{q(l("above"))}),{q(l("unknown"))})',note,l("unknown"))
        report.set_row(18,44)
        if styles:
            label_width=38 if lang=="bilingual" else 32
            for row,k in [(7,"allbad"),(8,"accepted"),(9,"input"),(10,"good"),(11,"waste"),
                          (12,"labor"),(13,"balance"),(14,"absbalance"),(15,"rate"),
                          (16,"yield"),(17,"productivity"),(18,"minutes")]:
                height,_=fit_row([l(k)],[label_width],font_pt=styles.body_pt,density=styles.density)
                report.set_row(row-1,height)
            height,_=fit_row([l("target")],[label_width],font_pt=styles.body_pt,density=styles.density)
            report.set_row(4,height)
        report.conditional_format("B19",{"type":"formula","criteria":f'=B19={q(l("above"))}',"format":failfmt})
        report.conditional_format("B19",{"type":"formula","criteria":f'=B19={q(l("within"))}',"format":passfmt})
        report.merge_range("A21:J22",l("warning"),note);report.merge_range("A23:J24",l("no_target")+" "+l("note"),note)
        report.merge_range("A26:D26",l("monthly"),title)
        report.write_row("A27",[l("monthlabel"),l("count"),l("rate"),l("target")],header);report.set_row(26,38)
        greg_en=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
        greg_fa=["ژانویه","فوریه","مارس","آوریل","مه","ژوئن","ژوئیه","اوت","سپتامبر","اکتبر","نوامبر","دسامبر"]
        for m in range(1,13):
            rr=27+m-1;er=rr+1
            entry=next(r for r in rows if (int(r["JalaliMonth"]) if calendar=="jalali" else date.fromisoformat(r["GregorianDate"]).month)==m)
            a,b=(entry["MonthEn"],entry["MonthFa"]) if calendar=="jalali" else (greg_en[m-1],greg_fa[m-1])
            report.write(rr,0,b if lang=="fa" else a if lang=="en" else b+" / "+a)
            args=f'{ref("status")},{q(ok)},{ref("month")},{m}'
            report.write_formula(rr,1,f'=COUNTIFS({args})',integer,0)
            den=f'SUMIFS({ref("input")},{args})';n=f'SUMIFS({ref("waste")},{args})'
            report.write_formula(rr,2,f'=IF({den}>0,{n}/{den},NA())',pct,"#N/A")
            report.write_formula(rr,3,'=IF(AND(ISNUMBER($B$5),$B$5>=0,$B$5<=1),$B$5,NA())',pct,"#N/A")
        chart=w.add_chart({"type":"column"})
        chart.add_series({"name":l("rate"),"categories":"=Report!$A$28:$A$39","values":"=Report!$C$28:$C$39","fill":{"color":token["actual"]},"border":{"none":True}})
        line=w.add_chart({"type":"line"})
        line.add_series({"name":l("target"),"categories":"=Report!$A$28:$A$39","values":"=Report!$D$28:$D$39","line":{"color":token.get("target",token["success"]),"width":2,"dash_type":"dash"}})
        chart.combine(line);chart.set_title({"name":l("monthly")});chart.set_y_axis({"num_format":"0%","min":0})
        chart.set_legend({"position":"bottom"});chart.show_blanks_as("gap");chart.set_size({"width":550,"height":285})
        polish_chart(chart,lang,token);report.insert_chart("E6",chart);report.freeze_panes(5,0);report.print_area("A1:J39")
        dashboard(w,lang,"production",year,calendar,token,theme=theme)
    return Path(output)

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("output",type=Path)
    p.add_argument("--lang",choices=("fa","en","bilingual"),default="fa")
    p.add_argument("--calendar",choices=("jalali","gregorian"),default="jalali")
    p.add_argument("--year",type=int,default=None);p.add_argument("--capacity",type=int,default=2,help="Initial blank table rows, not a maximum")
    p.add_argument("--design-request",type=Path,help="Optional P01-A design context JSON")
    a=p.parse_args()
    if a.output.suffix.lower()!=".xlsx" or a.output.exists():p.error("Choose a new .xlsx output path")
    build(a.output,a.lang,a.calendar,a.year if a.year is not None else (1405 if a.calendar=="jalali" else 2026),a.capacity,design_request=json.loads(a.design_request.read_text(encoding="utf-8")) if a.design_request else None)
    print(a.output)
