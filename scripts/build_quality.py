"""Blank quality evidence workbook. Review decisions are entered by authorized humans."""
import argparse,json
from datetime import date
from pathlib import Path
import xlsxwriter
from workbook_locale import LocalizedWorkbook, calendar_name, currency_name, unit_name, scope_name, persian_terms
from dashboard_design import dashboard, report_label, polish_chart
from build_production import calendar_rows
ROOT=Path(__file__).resolve().parents[1]

def build(output,lang,calendar,year,capacity=500):
    if lang not in ("fa","en","bilingual") or calendar not in ("jalali","gregorian") or not 1<=capacity<=2000:raise ValueError("locale/calendar/capacity")
    if Path(output).exists() or Path(output).suffix.lower()!=".xlsx":raise ValueError("choose a new XLSX")
    rows=calendar_rows(year,calendar)
    def tr(en,fa):return en if lang=="en" else fa if lang=="fa" else fa+" / "+en
    def q(s):return '"'+s.replace('"','""')+'"'
    t=json.loads((ROOT/"assets/design-tokens.json").read_text(encoding="utf-8"))["color"]
    passcode,failcode,unknown,invalid="PASS","FAIL","UNVERIFIED","INVALID"
    with LocalizedWorkbook(str(output),{"strings_to_formulas":False,"strings_to_urls":False},lang=lang,family="quality") as w:
        w.set_calc_mode("auto")
        rep=w.add_worksheet("Report");qc=w.add_worksheet("Checks");ca=w.add_worksheet("CAPA");cal=w.add_worksheet("Calendar")
        def f(**kw):return w.add_format({"font_name":"Calibri" if lang=="en" else "Tahoma","font_size":11,"font_color":t["text"],**kw})
        title=f(bg_color=t["header"],font_color=t["headerText"],font_size=16,bold=True,valign="vcenter")
        hdr=f(bg_color=t["header"],font_color=t["headerText"],bold=True,text_wrap=True,valign="vcenter")
        metric_label=report_label(w,lang,t)
        note=f(text_wrap=True,valign="vcenter")
        txt=f(bg_color=t["inputFill"],font_color=t["inputText"],num_format="@",locked=False)
        num=f(num_format="#,##0");pct=f(num_format="0.00%");df=f(num_format="yyyy-mm-dd")
        red=f(bg_color=t["dangerFill"],font_color=t["danger"]);green=f(bg_color=t["successFill"],font_color=t["success"])
        for s in (rep,qc,ca,cal):
            if lang!="en":s.right_to_left()
            s.hide_gridlines(2);s.set_zoom(100);s.set_landscape();s.set_paper(9);s.fit_to_pages(1,0);s.set_footer("&C&P / &N")
        cal.write_row(0,0,[tr("Date key","کلید تاریخ"),tr("Gregorian date","تاریخ میلادی"),tr("Jalali date","تاریخ شمسی")],hdr);cal.set_column("A:C",25);cal.freeze_panes(1,0)
        for i,r in enumerate(rows,1):
            cal.write_string(i,0,r["JalaliDate"] if calendar=="jalali" else r["GregorianDate"]);cal.write_datetime(i,1,date.fromisoformat(r["GregorianDate"]),df);cal.write_string(i,2,r["JalaliDate"])
        keys="Calendar!$A$2:$A$"+str(len(rows)+1);dates="Calendar!$B$2:$B$"+str(len(rows)+1)
        def date_expr(cell):
            norm=cell
            for digits in ("۰۱۲۳۴۵۶۷۸۹","٠١٢٣٤٥٦٧٨٩"):
                for a,b in zip(digits,"0123456789"):norm=f'SUBSTITUTE({norm},"{a}","{b}")'
            m=f"MATCH({norm},{keys},0)"
            return f'IFERROR(IF(AND(ISTEXT({cell}),{norm}=INDEX({keys},{m})),INDEX({dates},{m}),""),"")'
        def present(c):return f'AND(ISTEXT({c}),LEN(TRIM({c}))>0)'
        def heading(s,range1,range2,titletext,instructions):
            s.merge_range(range1,titletext,title);s.set_row(0,34)
            s.merge_range(range2,instructions,note);s.set_row(1,35);s.set_row(2,35)
        heading(qc,"A1:L1","A2:L3",tr("Expected QC check register","دفتر کنترل‌های مورد انتظار"),
                tr("Prepopulate every required check from the approved plan. Enter reviewed PASS/FAIL only with evidence. Critical Y/N; all due dates in selected year. Blank result is unresolved; no automatic release.",
                   "تمام کنترل‌های لازم از برنامه مصوب ثبت شوند. قبول یا رد فقط پس از بررسی و با شاهد؛ بحرانی بله یا خیر؛ تاریخ موعد در سال انتخابی. نتیجه خالی حل‌نشده؛ آزادسازی خودکار ندارد."))
        labels=[tr(*a) for a in [("Check ID","شناسه کنترل"),("Lot/product","بچ/محصول"),("Stage","مرحله"),("Critical Y/N","بحرانی (بله یا خیر)"),("Due date text","تاریخ موعد متنی"),("Spec/plan revision","نسخه حد/برنامه"),("Reviewed result","نتیجه بازبینی‌شده"),("Evidence ID","شناسه شاهد"),("Reviewer","بازبین"),("Due Gregorian","موعد میلادی"),("Calculated status","وضعیت محاسباتی"),("Critical unresolved","بحرانی حل‌نشده")]]
        qc.add_table(4,0,4+capacity,11,{"name":"tblQC","style":"Table Style Medium 2","columns":[{"header":a,"header_format":hdr} for a in labels]})
        qc.set_column("A:L",24 if lang=="bilingual" else 19);qc.set_column("F:I",25);qc.set_row(4,46);qc.freeze_panes(5,2);qc.repeat_rows(4)
        for r in range(5,5+capacity):
            x=r+1
            for j in range(9):qc.write_blank(r,j,None,txt)
            qc.write_formula(r,9,"="+date_expr(f"E{x}"),df,"")
            valid=f'AND({present(f"A{x}")},A{x}=TRIM(A{x}),SUMPRODUCT(--(tblQC[{labels[0]}]=A{x}))=1,{present(f"B{x}")},{present(f"C{x}")},OR(D{x}="Y",D{x}="N"),ISNUMBER(J{x}),{present(f"F{x}")})'
            reviewed=f'AND(OR(G{x}="PASS",G{x}="FAIL"),{present(f"H{x}")},{present(f"I{x}")})'
            qc.write_formula(r,10,f'=IFERROR(IF(COUNTA(A{x}:I{x})=0,"",IF({valid},IF({reviewed},UPPER(G{x}),"UNVERIFIED"),"INVALID")),"INVALID")',None,"")
            # All invalid input rows require review; critical flags on valid expected rows cannot be hidden by averages.
            qc.write_formula(r,11,f'=IF(K{x}="","",IF(AND(D{x}="Y",K{x}<>"PASS"),1,0))',num,"")
        qc.data_validation(5,3,4+capacity,3,{"validate":"list","source":["Y","N"]})
        qc.data_validation(5,6,4+capacity,6,{"validate":"list","source":["PASS","FAIL","UNVERIFIED"]})
        qc.conditional_format(5,0,4+capacity,11,{"type":"formula","criteria":'=AND($K6<>"",$K6<>"PASS")',"format":red})
        qc.protect()
        heading(ca,"A1:L1","A2:L3",tr("Corrective action register","دفتر اقدامات اصلاحی"),
                tr("Use OPEN/CLOSED as requested status. Closure requires cause, action, effectiveness evidence and authorized reviewer/date. All dates must be in selected year; cross-year cases require extended custom register.",
                   "وضعیت درخواستی باز یا مختومه. اختتام با علت، اقدام، شاهد اثربخشی و مسئول/تاریخ تایید. تاریخ‌ها در سال انتخابی؛ پرونده میان‌سالی نیازمند دفتر توسعه‌یافته."))
        cl=[tr(*a) for a in [("Case ID","شناسه پرونده"),("Finding/source","یافته/منبع"),("Owner","مسئول"),("Due date text","موعد متنی"),("Root cause","علت ریشه‌ای"),("Action","اقدام"),("Effectiveness evidence","شاهد اثربخشی"),("Closure approver","مسئول اختتام"),("Closure date text","تاریخ اختتام متنی"),("Requested state","وضعیت درخواستی"),("Due Gregorian","موعد میلادی"),("Calculated state","وضعیت محاسباتی")]]
        ca.add_table(4,0,4+capacity,11,{"name":"tblCAPA","style":"Table Style Medium 2","columns":[{"header":a,"header_format":hdr} for a in cl]})
        ca.set_column("A:L",22);ca.set_column("E:G",34);ca.set_row(4,48);ca.freeze_panes(5,2)
        for r in range(5,5+capacity):
            x=r+1
            for j in range(10):ca.write_blank(r,j,None,txt)
            ca.write_formula(r,10,"="+date_expr(f"D{x}"),df,"")
            close_date=date_expr(f"I{x}")
            base=f'AND({present(f"A{x}")},A{x}=TRIM(A{x}),SUMPRODUCT(--(tblCAPA[{cl[0]}]=A{x}))=1,{present(f"B{x}")},{present(f"C{x}")},ISNUMBER(K{x}),OR(J{x}="OPEN",J{x}="CLOSED"))'
            closed=f'AND({present(f"E{x}")},{present(f"F{x}")},{present(f"G{x}")},{present(f"H{x}")},ISNUMBER({close_date}),ISNUMBER(Report!$B$4),{close_date}<=Report!$B$4)'
            ca.write_formula(r,11,f'=IFERROR(IF(COUNTA(A{x}:J{x})=0,"",IF({base},IF(J{x}="CLOSED",IF({closed},"CLOSED","UNVERIFIED"),"OPEN"),"INVALID")),"INVALID")',None,"")
        ca.data_validation(5,9,4+capacity,9,{"validate":"list","source":["OPEN","CLOSED"]})
        ca.conditional_format(5,0,4+capacity,11,{"type":"formula","criteria":'=OR($L6="INVALID",$L6="UNVERIFIED")',"format":red})
        ca.protect()
        rep.set_column("A:A",40 if lang=="bilingual" else 34);rep.set_column("B:B",18);rep.set_column("C:H",13);rep.set_zoom(90)
        rep.merge_range("A1:H1",tr("Quality management dashboard","داشبورد مدیریت کیفیت"),title);rep.set_row(0,34)
        rep.merge_range("A2:H2",tr("Reporting year / calendar","سال گزارش / تقویم")+f": {year} | {calendar_name(calendar,lang)}",note)
        rep.write("A3",tr("As-of date (text from Calendar)","تاریخ مبنا (متن تقویم)"),hdr);rep.write_blank("B3",None,txt)
        rep.write("A4",tr("As-of Gregorian","تاریخ مبنا میلادی"),hdr);rep.write_formula("B4","="+date_expr("B3"),df,"")
        rep.merge_range("C3:H5",tr("All checks in the entered plan are shown, regardless of due date. Review plan completeness externally. As-of used only for CAPA overdue and closure. No release decision.","تمام کنترل‌های ثبت‌شده مستقل از موعد نمایش داده می‌شوند. تکمیل برنامه خارج فایل احراز شود. تاریخ مبنا فقط برای معوق و اختتام اقدامات اصلاحی؛ بدون تصمیم آزادسازی."),note)
        def qr(j):return f"tblQC[{labels[j]}]"
        def cr(j):return f"tblCAPA[{cl[j]}]"
        def write(r,en,fa,formula,fmt=num,cache=""):
            rep.write(f"A{r}",tr(en,fa),metric_label);rep.set_row(r-1,24 if lang!="bilingual" else 36);rep.write_formula(f"B{r}","="+formula,fmt,cache)
        for r,en,fa,code in [(6,"Passed checks","کنترل قبول","PASS"),(7,"Failed checks","کنترل رد","FAIL"),(8,"Unverified checks","کنترل تأییدنشده","UNVERIFIED"),(9,"Invalid input rows","ردیف ورودی نامعتبر","INVALID")]:
            write(r,en,fa,f'COUNTIF({qr(10)},"{code}")',num,0)
        write(10,"Expected entered checks (valid metadata)","کنترل مورد انتظار ثبت‌شده",'SUM(B6:B8)',num,0)
        write(11,"Evaluated coverage","پوشش کنترل معتبر",'IF(B10>0,(B6+B7)/B10,"")',pct)
        write(12,"Evaluated conformity","قبولی کنترل معتبر",'IF(B6+B7>0,B6/(B6+B7),"")',pct)
        write(13,"Critical unresolved entries","موارد بحرانی حل‌نشده",f'SUM({qr(11)})',num,0)
        write(15,"Open CAPA","اقدام اصلاحی باز",f'COUNTIF({cr(11)},"OPEN")',num,0)
        write(16,"Closed CAPA (evidence gate)","اختتام دارای شاهد",f'COUNTIF({cr(11)},"CLOSED")',num,0)
        write(17,"Unverified CAPA","اقدام تأییدنشده",f'COUNTIF({cr(11)},"UNVERIFIED")',num,0)
        write(18,"Invalid CAPA","اقدام نامعتبر",f'COUNTIF({cr(11)},"INVALID")',num,0)
        write(19,"Overdue unresolved CAPA","اقدام حل‌نشده معوق",f'IF(ISNUMBER(B4),COUNTIFS({cr(11)},"OPEN",{cr(10)},"<"&B4)+COUNTIFS({cr(11)},"UNVERIFIED",{cr(10)},"<"&B4),"")')
        review=tr("REVIEW REQUIRED","نیازمند بررسی")
        complete=tr("ENTERED CHECKS PASS — verify plan","کنترل ثبت‌شده قبول؛ برنامه بررسی شود")
        write(21,"Review status (not release)","وضعیت بررسی (نه آزادسازی)",f'IF(OR(B10=0,B7+B8+B9+B13+B15+B17+B18>0),{q(review)},{q(complete)})',note,review)
        rep.set_row(20,52)
        rep.conditional_format("B21",{"type":"formula","criteria":f'=B21={q(review)}',"format":red})
        rep.conditional_format("B6:B9",{"type":"formula","criteria":"=AND(ROW()>6,ISNUMBER(B6),B6>0)","format":red})
        rep.conditional_format("B13",{"type":"cell","criteria":">","value":0,"format":red})
        chart=w.add_chart({"type":"column"})
        chart.add_series({"name":tr("Checks","کنترل‌ها"),"categories":"=Report!$A$6:$A$9","values":"=Report!$B$6:$B$9","points":[{"fill":{"color":c}} for c in (t["success"],t["danger"],t["warning"],t["mutedText"])]})
        chart.set_title({"name":tr("Entered check outcomes","نتایج کنترل‌های ثبت‌شده")});chart.set_legend({"none":True});chart.set_y_axis({"min":0,"num_format":"0"});chart.set_size({"width":530,"height":315});polish_chart(chart,lang,t);rep.insert_chart("C6",chart)
        rep.freeze_panes(5,0);rep.print_area("A1:H22");rep.protect()
        dashboard(w,lang,"quality",year,calendar,t)
    return Path(output)
if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("output",type=Path);p.add_argument("--lang",choices=("fa","en","bilingual"),default="fa");p.add_argument("--calendar",choices=("jalali","gregorian"),default="jalali");p.add_argument("--year",type=int,required=True);p.add_argument("--capacity",type=int,default=500)
    a=p.parse_args();build(a.output,a.lang,a.calendar,a.year,a.capacity);print(a.output)
