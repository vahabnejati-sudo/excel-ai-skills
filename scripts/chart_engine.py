"""P02: chart selection and live single-chart overflow display.

All plotted values use one unit and one value axis. Clipping is a reversible
display-only transform, never a change to source observations or thresholds.
The caller reserves a helper rectangle, supplies fixed comparison categories
and owns source formulas and their initial cached numeric values.
"""
from dataclasses import dataclass
from numbers import Real
import math
from xlsxwriter.utility import xl_rowcol_to_cell, xl_range_abs, quote_sheetname
from layout_engine import write_selector

FORMATS={"decimal":"#,##0.00","percent":"0.00%","integer":"#,##0",
         "mass":"#,##0.000","precise":"0.###############"}

def choose_chart(intent, *, count, units, long_labels=False):
    """Recommendation, not automatic conversion of unrelated series."""
    if type(count) is not int or count<1 or not units:
        raise ValueError("Provide category count and explicit units")
    if intent=="relationship":
        if len(units)!=2:raise ValueError("Scatter requires two declared variables")
        return "scatter"
    if len(set(units))!=1:
        raise ValueError("Separate incompatible units; do not conceal them with an axis")
    if intent=="trend":return "line"
    if intent=="comparison":return "bar" if long_labels or count>12 else "column"
    if intent=="composition":return "stacked"
    if intent=="distribution":return "histogram_recommendation"
    raise ValueError("Unknown chart intent")

def finite(v):
    return isinstance(v,Real) and not isinstance(v,bool) and math.isfinite(v)

@dataclass(frozen=True)
class Scale:
    cap: float | None
    shortened: tuple
    reason: str

def plan_scale(values, *, ratio=10, readable=True, thresholds=()):
    """Independent reference calculation for cached preview and tests.

    Only a single isolated maximum is eligible. For negative values, multiple
    large values, zero-only peers, or thresholds outside the cap, use full scale.
    Thresholds are never shortened. The ratio is a visual heuristic.
    """
    if not finite(ratio) or ratio<=1.1:raise ValueError("Ratio must exceed 1.1")
    data=[v for v in values if finite(v)]
    normal=Scale(None,(),"full")
    if not readable or len(data)<3 or min(data)<0:return normal
    ordered=sorted(data,reverse=True)
    peak,peer=ordered[:2]
    if peer<=0 or peak<=ratio*peer:return normal
    # Do not round small magnitudes up to an unrelated scale. A fixed 10%
    # headroom is sufficient to distinguish the peer from the shortened peak.
    cap=peer*1.1
    if any(finite(t) and (t<0 or t>cap) for t in thresholds):return normal
    return Scale(cap,tuple(i for i,v in enumerate(values) if finite(v) and v>cap),"isolated maximum")

def segments(value,scale):
    """Regular, overflow bottom, white break, overflow top."""
    if not finite(value):return (None,)*4
    if scale.cap is None or value<=scale.cap:return (value,0,0,0)
    return (0,scale.cap*.72,scale.cap*.06,scale.cap*.22)

@dataclass(frozen=True)
class Observation:
    label: str
    formula: str
    cached: float | None = None

def _quote(text):
    return '"'+str(text).replace('"','""')+'"'

def _ref(sheet,row,col):
    return quote_sheetname(sheet.name)+"!"+xl_rowcol_to_cell(row,col,True,True)

def _range(sheet,r1,c,r2):
    return quote_sheetname(sheet.name)+"!"+xl_range_abs(r1,c,r2,c)

def _display(v,kind):
    if not finite(v):return ""
    if kind=="percent":return format(v,".2%")
    if kind=="integer":return format(v,",.0f")
    if kind=="mass":return format(v,",.3f")
    if kind=="precise":return format(v,".15g")
    return format(v,",.2f")

def adaptive_column(workbook, report, helper, observations, *, theme,
                    title, unit, anchor="A12", helper_row=0, helper_col=0,
                    control_row=4, control_col=0, ratio=10, number="decimal",
                    thresholds=None, width=720, height=340):
    """Create a native chart with a real dropdown and formula-linked labels.

    observations: fixed comparison domain (e.g. months), formula expressions
    supplied by caller returning numeric value or missing. Source tables can
    grow behind these expressions; this function does not invent new categories.
    thresholds: optional mapping target/limit -> Observation list of same length.
    Helper block: two control/metadata rows plus header and one row per point.
    Caller reserves all cells/anchor and avoids overlapping content.
    """
    if number not in FORMATS:raise ValueError("Unsupported numeric format")
    if not isinstance(unit,str) or not unit.strip():raise ValueError("Unit required")
    if not finite(ratio) or ratio<=1.1:raise ValueError("Ratio must exceed 1.1")
    if not 3<=len(observations)<=60:raise ValueError("Use 3..60 comparison points")
    thresholds=thresholds or {}
    if set(thresholds)-{"target","limit"}:raise ValueError("Only target and limit thresholds supported")
    for rows in thresholds.values():
        if len(rows)!=len(observations):raise ValueError("Threshold domain mismatch")
    for obs in list(observations)+[o for rows in thresholds.values() for o in rows]:
        if not isinstance(obs,Observation) or not isinstance(obs.label,str) or not obs.label or not isinstance(obs.formula,str) or not obs.formula.startswith("="):
            raise ValueError("Each observation requires label and source formula")
        if obs.cached is not None and not finite(obs.cached):raise ValueError("Invalid numeric cache")
    for rows in thresholds.values():
        if [o.label for o in rows]!=[o.label for o in observations]:raise ValueError("Threshold category mismatch")
    lang=theme["context"]["locale"]
    def tr(fa,en):return fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    color=theme["color"]
    readable,full=tr("خوانا","Readable"),tr("مقیاس واقعی","Full scale")
    body=workbook.add_format({"font_name":"Tahoma" if lang!="en" else "Calibri","font_color":color["text"],"num_format":FORMATS[number]})
    inputfmt=workbook.add_format({"bg_color":color["inputFill"],"font_color":color["inputText"],"bold":True,"align":"center"})
    note=workbook.add_format({"font_color":color["mutedText"],"text_wrap":True})
    head=workbook.add_format({"bg_color":color["header"],"font_color":color["headerText"],"bold":True,"text_wrap":True})
    report.write_string(control_row,control_col,tr("حالت نمایش","Display mode"),note)
    write_selector(report,control_row,control_col+1,[readable,full],readable,inputfmt)
    mode=_ref(report,control_row,control_col+1)
    r,c=helper_row,helper_col
    helper.write_string(r,c,tr("نسبت اختلاف نمایشی","Display ratio"),note)
    helper.write_number(r,c+1,ratio,workbook.add_format({"num_format":"0.00"}))
    ratio_ref=_ref(helper,r,c+1)
    # A nonpositive cap means full scale. Error-safe helper values preserve blanks.
    start,end=r+3,r+2+len(observations)
    vr=_range(helper,start,c+1,end)
    threshold_cols={role:c+8+2*i for i,role in enumerate(thresholds)}
    threshold_ranges=[_range(helper,start,col,end) for col in threshold_cols.values()]
    cap_expr=f"LARGE({vr},2)*1.1"
    gate=[f'{mode}={_quote(readable)}',f"COUNT({vr})>=3",f"MIN({vr})>=0",
          f"LARGE({vr},2)>0",f"MAX({vr})>{ratio_ref}*LARGE({vr},2)",f"{ratio_ref}>1.1"]
    for rng in threshold_ranges:
        gate.extend([f"MIN({rng})>=0",f"MAX({rng})<={cap_expr}"])
    # Actual/threshold helper cells return "" for missing values so aggregate
    # functions ignore them; plot-only cells use NA() to avoid false zeros.
    cap_formula="=IFERROR(IF(AND("+",".join(gate)+"),"+cap_expr+",0),0)"
    scale=plan_scale([o.cached for o in observations],ratio=ratio,
                     thresholds=[o.cached for rows in thresholds.values() for o in rows])
    cap_ref=_ref(helper,r,c+3)
    helper.write_string(r,c+2,tr("سقف نمایشی","Display cap"),note)
    helper.write_formula(r,c+3,cap_formula,body,scale.cap or 0)
    headers=[tr("دسته","Category"),tr("مقدار واقعی","Actual value"),
             tr("برچسب نمودار","Chart label"),tr("مقدار عادی","Regular"),
             tr("بخش پایین","Lower"),tr("شکست","Break"),
             tr("بخش بالا","Upper"),tr("برچسب مقدار بزرگ","Overflow label")]
    for role in thresholds:
        name=tr("هدف","Target") if role=="target" else tr("حد","Limit")
        headers.extend([name,name+" | "+tr("نمودار","Plot")])
    helper.write_row(r+2,c,headers,head)
    helper.set_column(c,c,18);helper.set_column(c+1,c+len(headers)-1,18)
    overflow_labels=[]
    for i,o in enumerate(observations,start):
        helper.write_string(i,c,o.label)
        expr=o.formula[1:]
        # No value is calculated from the display transformation.
        helper.write_formula(i,c+1,f'=IFERROR(IF(ISNUMBER({expr}),{expr},""),"")',body,o.cached if o.cached is not None else "")
        x=_ref(helper,i,c+1);cat=_ref(helper,i,c)
        cut=f"AND({cap_ref}>0,{x}>{cap_ref})"
        val=f'TEXT({x},{_quote(FORMATS[number])})'
        label=f'=IF(ISNUMBER({x}),{cat}&" | "&{val}&IF({cut}," ↑",""),{cat}&" | "&{_quote(tr("بدون داده","No data"))})'
        actual=_display(o.cached,number)
        shortened=(i-start) in scale.shortened
        helper.write_formula(i,c+2,label,None,o.label+" | "+(actual+(" ↑" if shortened else "") if actual else tr("بدون داده","No data")))
        parts=segments(o.cached,scale)
        formulas=[f"IF({cut},0,{x})",f"IF({cut},{cap_ref}*0.72,0)",
                  f"IF({cut},{cap_ref}*0.06,0)",f"IF({cut},{cap_ref}*0.22,0)"]
        for j,f in enumerate(formulas):
            helper.write_formula(i,c+3+j,f"=IF(ISNUMBER({x}),{f},NA())",body,parts[j] if parts[j] is not None else "#N/A")
        helper.write_formula(i,c+7,f'=IF(AND(ISNUMBER({x}),{cut}),"↑ "&{val},"")',None,"↑ "+actual if shortened else "")
        overflow_labels.append({"value":"="+_ref(helper,i,c+7),"font":{"color":"#FFFFFF","bold":True}})
        # Exact values are always in the dynamic category labels, including zero.
        for role,rows in thresholds.items():
            t=rows[i-start];texpr=t.formula[1:]
            raw_col=threshold_cols[role]
            helper.write_formula(i,raw_col,f'=IFERROR(IF(ISNUMBER({texpr}),{texpr},""),"")',body,t.cached if t.cached is not None else "")
            tref=_ref(helper,i,raw_col)
            helper.write_formula(i,raw_col+1,f'=IF(ISNUMBER({tref}),{tref},NA())',body,t.cached if t.cached is not None else "#N/A")
    categories="="+_range(helper,start,c+2,end)
    chart=workbook.add_chart({"type":"column","subtype":"stacked"})
    series=[(tr("عملکرد","Actual"),color["actual"]),(tr("ستون کوتاه‌شده","Shortened column"),color["overflow"]),
            (tr("شکست نمایشی","Display break"),"#FFFFFF"),(tr("بخش بالا","Upper segment"),color["overflow"])]
    for j,(name,clr) in enumerate(series):
        opts={"name":name,"categories":categories,"values":"="+_range(helper,start,c+3+j,end),
              "fill":{"color":clr},"border":{"none":True},"gap":75,"overlap":100}
        if j==3:opts["data_labels"]={"custom":overflow_labels,"position":"inside_end"}
        chart.add_series(opts)
    if thresholds:
        lines=workbook.add_chart({"type":"line"})
        for role,col in threshold_cols.items():
            lines.add_series({"name":tr("هدف","Target") if role=="target" else tr("حد","Limit"),
                              "categories":categories,"values":"="+_range(helper,start,col+1,end),
                              "line":{"color":color[role],"width":2.25,"dash_type":"dash" if role=="target" else "solid"}})
        chart.combine(lines)
        chart.set_legend({"position":"bottom","delete_series":[1,2,3]})
    else:
        chart.set_legend({"none":True})
    chart.set_title({"name":title+" | "+tr("↑ شکست نمایشی","↑ display break")})
    chart.set_y_axis({"name":unit+" | "+tr("مقیاس نمایش","Display scale"),"num_format":FORMATS[number],
                      "major_gridlines":{"visible":True,"line":{"color":"#E2E8F0","width":.5}}})
    chart.set_x_axis({"num_font":{"size":9},"label_position":"low"})
    chart.set_plotarea({"fill":{"color":"#FFFFFF"},"border":{"none":True}})
    chart.set_chartarea({"fill":{"color":"#FFFFFF"},"border":{"color":color["border"]}})
    chart.show_blanks_as("gap")
    chart.set_size({"width":width,"height":height})
    report.insert_chart(anchor,chart)
    return {"chart":chart,"cap_formula":cap_formula,"initial_scale":scale,"helper_range":(r,c,end,c+len(headers)-1)}
