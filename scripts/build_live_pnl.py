"""P07-B1: transaction-based management P&L, one currency and entity."""
import argparse
import json
from datetime import date
from pathlib import Path
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name
from finance_math import PNL_FIELDS, SIGNED, pnl, d
from build_finance import NAMES
from build_live_pair import serial
from consulting_engine import consult
from theme_engine import resolve
from format_engine import NativeStyles, fit_column
from layout_engine import merge_text, approved_logo
from data_engine import native_checks
from report_engine import Period, validate_periods, quoted
from formula_engine import ratio_formula, literal_criteria

ORDER=("sales","returns","discounts","net_sales","cogs","gross_profit","selling","admin",
       "other_operating","operating_profit","finance","other_nonoperating","pretax_profit",
       "tax","net_profit","gross_margin","net_margin")
SCENARIOS=("actual","budget")

def prepare(req):
    if not isinstance(req,dict) or set(req)-{"consult","design","entity","currency","scale","periods","demo_rows","demo_closed"}:
        raise ValueError("Invalid request fields")
    plan=consult(req["consult"])
    if plan["mode"]!="build" or plan["domain"]!="finance" or not req["consult"].get("live",True):
        raise ValueError("Declare live finance build")
    for key in ("entity","currency","scale"):
        if not isinstance(req.get(key),str) or not req[key].strip():raise ValueError("Declare entity, currency, scale")
    theme=resolve({**req.get("design",{}),"locale":plan["language"],"archetype":"finance"})
    periods=[Period(p["label"],date.fromisoformat(p["start"]),date.fromisoformat(p["end"])) for p in req["periods"]]
    validate_periods(periods)
    if not 3<=len(periods)<=12 or any(a.end!=b.start for a,b in zip(periods,periods[1:])):
        raise ValueError("Provide 3..12 consecutive recognition windows")
    for p in periods:serial(p.start);serial(p.end)
    return plan,theme,periods

def oracle(rows,periods,closed,scenario):
    """Independent expected values; zero only for approved coverage."""
    if any((p.label,scenario) not in closed for p in periods):return None
    components={k:0 for k in PNL_FIELDS}
    for _,dt,sc,k,value in rows:
        if sc==scenario and any(p.start<=dt<p.end for p in periods):
            components[k]+=d(value,k in SIGNED)
    return pnl([components])

def build(path,req,*,demo=False):
    plan,theme,periods=prepare(req)
    lang=plan["language"]
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    label=lambda k:t(NAMES[k][1],NAMES[k][0])
    scnames={k:t("واقعی","Actual") if k=="actual" else t("بودجه","Budget") for k in SCENARIOS}
    approved,opened=t("تأیید شده","Approved"),t("باز","Open")
    all_label=t("کل دوره","All periods")
    validate_periods([Period(all_label,periods[0].start,periods[-1].end)]+periods)
    rows=[];seen=set()
    for raw in req.get("demo_rows",[]) if demo else []:
        ident,dt,sc,k,value=raw
        if not isinstance(ident,str) or not ident.strip() or ident!=ident.strip() or "  " in ident or ident in seen:
            raise ValueError("Invalid or duplicate synthetic transaction ID")
        seen.add(ident);dt=date.fromisoformat(dt)
        if not any(p.start<=dt<p.end for p in periods) or sc not in SCENARIOS or k not in PNL_FIELDS or type(value) not in (int,float):
            raise ValueError("Invalid synthetic transaction")
        d(value,k in SIGNED);rows.append((ident,dt,sc,k,value))
    closed=set()
    for i,sc in req.get("demo_closed",[]) if demo else []:
        if type(i) is not int or not 1<=i<=len(periods) or sc not in SCENARIOS:raise ValueError("Invalid closure fixture")
        closed.add((periods[i-1].label,sc))
    initial={sc:oracle(rows,periods,closed,sc) for sc in SCENARIOS}
    path=Path(path)
    if path.exists() or path.suffix.lower()!=".xlsx":raise ValueError("Choose new XLSX path")
    with xlsxwriter.Workbook(str(path),{"strings_to_formulas":False,"strings_to_urls":False}) as w:
        st=NativeStyles(w,theme)
        report=w.add_worksheet(t("گزارش","Report").replace(" / "," - "))
        data=w.add_worksheet(t("تراکنش‌ها","Transactions").replace(" / "," - "))
        cfg=w.add_worksheet(t("تنظیمات","Settings").replace(" / "," - "))
        rq="'"+report.name+"'!";dq="'"+data.name+"'!";cq="'"+cfg.name+"'!"
        for s in (report,data,cfg):
            s.hide_gridlines(2);s.set_zoom(100);s.set_default_row(21)
            s.set_landscape();s.set_paper(9);s.fit_to_pages(1,0);s.set_tab_color(theme["color"]["header"])
            if lang!="en":s.right_to_left()
        report.set_column("A:A",39 if lang=="bilingual" else 31);report.set_column("B:D",23);report.set_column("E:E",3);report.set_column("F:L",13)
        logo=approved_logo(theme,max_width=140,max_height=36)
        if logo:
            merge_text(report,0,0,1,9,t("سود و زیان مدیریتی","Management P&L"),st.get("title"))
            merge_text(report,0,10,1,11,"",st.get("calculated"))
            stream,sx,sy=logo
            if report.insert_image(0,10,"logo",{"image_data":stream,"x_scale":sx,"y_scale":sy,"x_offset":4,"y_offset":4})!=0:raise ValueError("Logo embedding failed")
        else:merge_text(report,0,0,1,11,t("سود و زیان مدیریتی","Management P&L"),st.get("title"))
        report.set_row(0,23);report.set_row(1,16)
        merge_text(report,2,0,2,11," | ".join([req["entity"],req["currency"],req["scale"],t("نمونه ساختگی","Synthetic example") if demo else t("داده خام","Raw input")]),st.get("note"))
        report.set_row(2,26)
        report.write_string("A5",t("دوره","Period"),st.get("label"))
        report.write_string("B5",all_label,st.get("input","text"))
        report.write_url("F5","internal:"+dq+"A1",st.get("input","text"),t("تراکنش‌ها","Transactions"))
        report.write_url("H5","internal:"+cq+"A1",st.get("input","text"),t("تأیید پوشش","Coverage"))
        merge_text(report,5,5,7,11,t("گزارش مدیریتی؛ پس از تغییر تراکنش، پوشش دوره دوباره بررسی شود. مالیات و بهای فروش‌رفته از سند معتبر وارد می‌شوند.","Management report; re-review coverage after changes. Enter supported tax and actual COGS."),st.get("note"))
        cfg.set_column("A:A",30);cfg.set_column("B:E",22);cfg.set_column("G:G",38);cfg.set_column("I:I",28)
        merge_text(cfg,0,0,0,4,t("تنظیمات و تأیید پوشش","Settings and coverage"),st.get("title"))
        merge_text(cfg,1,0,1,4,t("پس از تطبیق کامل دوره تأیید کنید؛ پس از تغییر داده بازبینی کنید.","Approve after reconciliation; review after any data change."),st.get("note"));cfg.set_row(1,32)
        cfg.write_row("A4",[t("دوره","Period"),t("شروع","Start"),t("پایان انحصاری","Exclusive end"),*scnames.values()],st.get("header"))
        cfg.write_string("G4",t("طبقه حساب","Account class"),st.get("header"))
        for i,k in enumerate(PNL_FIELDS,4):cfg.write_string(i,6,label(k))
        cfg.write_string("I4",all_label)
        for i,p in enumerate(periods,4):
            cfg.write_string(i,0,p.label);cfg.write_datetime(i,1,p.start,st.get("calculated","date"));cfg.write_datetime(i,2,p.end,st.get("calculated","date"))
            cfg.write_string(i+1,8,p.label)
            for j,sc in enumerate(SCENARIOS,3):
                cfg.write_string(i,j,approved if (p.label,sc) in closed else opened,st.get("input","text"))
                cfg.data_validation(i,j,i,j,{"validate":"list","source":[opened,approved],"ignore_blank":False})
        last=4+len(periods)
        w.define_name("FinancePeriods","="+cq+"$I$4:$I$"+str(last))
        w.define_name("FinanceAccounts","="+cq+"$G$5:$G$14")
        report.data_validation("B5",{"validate":"list","source":"=FinancePeriods","ignore_blank":False})
        # Compare configuration with declared windows, so accidental edits block reports.
        checks=[f"SUMPRODUCT(--EXACT(FinancePeriods,{rq}$B$5))=1",f"EXACT({cq}$I$4,{quoted(all_label)})"]
        for i,p in enumerate(periods,5):
            checks.extend([f"EXACT({cq}$A"+str(i)+","+quoted(p.label)+")",
                           f"EXACT({cq}$I"+str(i)+","+quoted(p.label)+")",
                           f"{cq}$B"+str(i)+"="+str(serial(p.start)),
                           f"{cq}$C"+str(i)+"="+str(serial(p.end))])
        cfg.write_formula("K1","=IFERROR(AND("+",".join(checks)+"),FALSE)",None,True)
        match="MATCH($B$5,"+cq+"$A$5:$A$"+str(last)+",0)"
        start='IF(EXACT($B$5,'+quoted(all_label)+'),'+cq+'$B$5,INDEX('+cq+'$B$5:$B$'+str(last)+','+match+'))'
        end='IF(EXACT($B$5,'+quoted(all_label)+'),'+cq+'$C$'+str(last)+',INDEX('+cq+'$C$5:$C$'+str(last)+','+match+'))'
        report.write_string("A6",t("شروع","Start"),st.get("label"));report.write_string("C6",t("تا قبل از","Before"),st.get("label"))
        report.write_formula("B6",f'=IF({cq}$K$1,{start},"")',st.get("calculated","date"),serial(periods[0].start))
        report.write_formula("D6",f'=IF({cq}$K$1,{end},"")',st.get("calculated","date"),serial(periods[-1].end))
        names=[t("شناسه سند و ردیف","Document line ID"),t("تاریخ شناسایی میلادی","Recognition date"),t("سناریو","Scenario"),
               t("طبقه حساب","Account class"),t("مبلغ","Amount"),t("وضعیت","Status")]
        ident,dh,sch,ah,mh,sh=names
        valid,invalid=t("معتبر","Valid"),t("نامعتبر","Invalid")
        merge_text(data,0,0,0,5,t("تراکنش‌های خام طبقه‌بندی‌شده","Classified source transactions"),st.get("title"));data.set_row(0,32)
        merge_text(data,1,0,1,5,t("شناسه ردیف یکتا؛ مبلغ مثبت به‌جز حساب‌های خالص و مالیات مستند.","Unique line ID; positive magnitudes except signed net accounts and supported tax."),st.get("note"));data.set_row(1,32)
        fmts=[st.get("input","text"),st.get("input","date"),st.get("input","text"),st.get("input","text"),st.get("input","currency"),st.get("calculated")]
        displayed=[(i,dt,scnames[sc],label(k),v) for i,dt,sc,k,v in rows];specs=[];fits=[]
        for j,h in enumerate(names):
            fit=fit_column(h,[r[j] for r in displayed if j<len(r)],kind=["identifier","date","text","description","currency","status"][j],density=st.density)
            fits.append(fit);data.set_column(j,j,fit.width,fmts[j]);specs.append({"header":h,"header_format":st.get("header"),"format":fmts[j]})
        data.set_row(3,max(f.header_height for f in fits))
        ref=lambda h:"[[#This Row],["+h+"]]"
        base=native_checks("FinanceEntries",[(ident,"identifier",True),(dh,"date",True),(sch,"text",True),(ah,"text",True),(mh,"number",True)],[ident],valid=valid,invalid=invalid)
        allowed=lambda cell,options:"OR("+",".join(f"EXACT({cell},{quoted(x)})" for x in options)+")"
        tests=[f'EXACT({base[1:]},{quoted(valid)})',allowed(ref(sch),list(scnames.values())),allowed(ref(ah),[label(k) for k in PNL_FIELDS]),
               f'OR({ref(mh)}>=0,{allowed(ref(ah),[label(k) for k in PNL_FIELDS if k in SIGNED])})',
               f'{ref(dh)}>={serial(periods[0].start)}',f'{ref(dh)}<{serial(periods[-1].end)}']
        empty="COUNTA("+",".join(ref(h) for h in names[:-1])+")=0"
        status=f'=IFERROR(IF({empty},"",IF(AND({",".join(tests)}),{quoted(valid)},{quoted(invalid)})),{quoted(invalid)})'
        specs[-1]["formula"]=status
        cap=max(2,len(rows));data.add_table(3,0,3+cap,5,{"name":"FinanceEntries","style":None,"columns":specs})
        for i in range(cap):
            row=displayed[i] if i<len(displayed) else None
            if row:
                for j,x in enumerate(row):
                    if j==1:data.write_datetime(i+4,j,x,fmts[j])
                    else:data.write(i+4,j,x,fmts[j])
            data.write_formula(i+4,5,status,fmts[-1],valid if row else "")
        data.data_validation("C5:C1048576",{"validate":"list","source":list(scnames.values())})
        data.data_validation("D5:D1048576",{"validate":"list","source":"=FinanceAccounts"})
        data.conditional_format("F5:F1048576",{"type":"cell","criteria":"==","value":quoted(invalid),"format":st.get("danger")})
        data.freeze_panes(4,2)
        report.write_string("A8",t("ردیف‌های نامعتبر","Invalid records"),st.get("label"))
        report.write_formula("B8",f'=COUNTIF(FinanceEntries[{sh}],{literal_criteria(invalid)})',st.get("calculated","integer"),0)
        report.conditional_format("B8",{"type":"cell","criteria":">","value":0,"format":st.get("danger")})
        report.write_row("A10",[t("پوشش تأییدشده","Approved coverage"),*scnames.values()],st.get("header"))
        for j,sc in enumerate(SCENARIOS):
            col=xl_col_to_name(j+3)
            rng=cq+"$"+col+"$5:$"+col+"$"+str(last)
            complete=f'SUMPRODUCT(--EXACT({rng},{quoted(approved)}))={len(periods)}'
            single=f'EXACT(INDEX({rng},{match}),{quoted(approved)})'
            ready=f'IFERROR(AND({cq}$K$1,$B$8=0,IF(EXACT($B$5,{quoted(all_label)}),{complete},{single})),FALSE)'
            cfg.write_formula(2,9+j,"="+ready,None,initial[sc] is not None)
            flag=cq+"$"+xl_col_to_name(9+j)+"$3"
            report.write_formula(10,j+1,f'=IF({flag},{quoted(approved)},{quoted(t("تکمیل نشده","Not ready"))})',st.get("calculated"),approved if initial[sc] is not None else t("تکمیل نشده","Not ready"))
        report.write_row("A13",[t("حساب / شاخص","Account / KPI"),*scnames.values(),t("انحراف مطلوب","Favorable variance")],st.get("header"));report.set_row(12,34)
        pos={k:14+i for i,k in enumerate(ORDER)}
        for k in ORDER:
            rn=pos[k];report.write_string(rn-1,0,label(k),st.get("label" if k in PNL_FIELDS else "total"))
            for j,sc in enumerate(SCENARIOS):
                col=xl_col_to_name(j+1);rr=lambda x:col+str(pos[x])
                if k in PNL_FIELDS:
                    expr=f'SUMIFS(FinanceEntries[{mh}],FinanceEntries[{sh}],{literal_criteria(valid)},FinanceEntries[{sch}],{literal_criteria(scnames[sc])},FinanceEntries[{ah}],{literal_criteria(label(k))},FinanceEntries[{dh}],">="&$B$6,FinanceEntries[{dh}],"<"&$D$6)'
                else:
                    expr={"net_sales":f'{rr("sales")}-{rr("returns")}-{rr("discounts")}',
                          "gross_profit":f'{rr("net_sales")}-{rr("cogs")}',
                          "operating_profit":f'{rr("gross_profit")}-{rr("selling")}-{rr("admin")}+{rr("other_operating")}',
                          "pretax_profit":f'{rr("operating_profit")}-{rr("finance")}+{rr("other_nonoperating")}',
                          "net_profit":f'{rr("pretax_profit")}-{rr("tax")}',
                          "gross_margin":ratio_formula(rr("gross_profit"),rr("net_sales"))[1:],
                          "net_margin":ratio_formula(rr("net_profit"),rr("net_sales"))[1:]}[k]
                value=initial[sc][k] if initial[sc] is not None else None
                report.write_formula(rn-1,j+1,f'=IF({cq}${xl_col_to_name(9+j)}$3,{expr},"")',st.get("calculated","percent" if k.endswith("margin") else "currency"),float(value) if value is not None else "")
            expense=k in ("returns","discounts","cogs","selling","admin","finance","tax")
            diff=f'C{rn}-B{rn}' if expense else f'B{rn}-C{rn}'
            av=initial["actual"][k] if initial["actual"] is not None else None
            bv=initial["budget"][k] if initial["budget"] is not None else None
            delta=(bv-av if expense else av-bv) if av is not None and bv is not None else None
            report.write_formula(rn-1,3,f'=IF(COUNT(B{rn}:C{rn})=2,{diff},"")',st.get("calculated","percent" if k.endswith("margin") else "currency"),float(delta) if delta is not None else "")
        report.conditional_format("D14:D30",{"type":"formula","criteria":"=AND(ISNUMBER(D14),D14<0)","format":st.get("danger")})
        report.conditional_format("D14:D30",{"type":"formula","criteria":"=AND(ISNUMBER(D14),D14>0)","format":st.get("success")})
        # Signed profits use one true-scale axis. Explicit NA for unpublished values.
        chart=w.add_chart({"type":"column"});rn=pos["net_profit"]
        for j,sc in enumerate(SCENARIOS):
            col=xl_col_to_name(j+1);cache=initial[sc]["net_profit"] if initial[sc] is not None else None
            cfg.write_formula(1,9+j,f'=IF(ISNUMBER({rq}{col}{rn}),{rq}{col}{rn},NA())',None,float(cache) if cache is not None else "#N/A")
            chart.add_series({"name":scnames[sc],"categories":[report.name,rn-1,0,rn-1,0],"values":[cfg.name,1,9+j,1,9+j],"fill":{"color":theme["color"]["actual"] if j==0 else theme["color"]["budget"]}})
        chart.set_title({"name":t("سود خالص دوره انتخابی","Selected period net profit")});chart.set_legend({"position":"bottom"});chart.show_blanks_as("gap");chart.set_size({"width":590,"height":300});report.insert_chart("F13",chart)
        report.freeze_panes(13,1);report.print_area("A1:L30")
        data.repeat_rows(3);data.print_area(0,0,3+cap,5);cfg.print_area(0,0,max(last,14),6)
    return {"expected":initial,"visual_acceptance":"NOT RUN","source_status":plan["source_status"]}

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("request",type=Path);p.add_argument("output",type=Path);p.add_argument("--demo",action="store_true")
    a=p.parse_args();print(json.dumps(build(a.output,json.loads(a.request.read_text(encoding="utf-8")),demo=a.demo),default=str,ensure_ascii=False))
