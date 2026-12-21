"""P01-B: reusable native Excel formatting and bounded content sizing.

Sizing is an estimate, not a substitute for visual checks in the target Excel.
No data values, formulas, sheet names, or existing workbook styles are mutated.
Callers opt in when creating new cells and ranges.
"""
import math
import textwrap
import unicodedata
from dataclasses import dataclass
from decimal import Decimal
from datetime import date, datetime
from numbers import Real

NUMBER_FORMATS = {
    "text": "@", "integer": "#,##0", "number": "#,##0.00",
    "mass": "#,##0.000", "percent": "0.00%", "currency": "#,##0.00;(#,##0.00);0.00",
    "date": "yyyy-mm-dd", "time": "hh:mm", "duration": "[h]:mm",
    "decimal_hours": "#,##0.00", "ratio": "0.000",
}
LIMITS = {
    "identifier": (14, 26), "text": (14, 36), "description": (20, 44),
    "integer": (10, 22), "number": (12, 24), "date": (13, 21),
    "status": (14, 24), "percent": (11, 21), "currency": (14, 28),
    "time": (12, 21),
}

def visible_width(value):
    """Approximate displayed character units, respecting combining marks and newlines."""
    text=str(value)
    widths=[]
    for line in text.splitlines() or [""]:
        width=0.0
        for ch in line:
            if unicodedata.category(ch) in ("Mn","Me","Cf"):
                continue
            if ch=="\t":
                width+=4
            elif unicodedata.east_asian_width(ch) in ("W","F"):
                width+=2
            elif ch in "il.,:;|!":
                width+=.55
            elif ch in "MW@%":
                width+=1.35
            elif "\u0600"<=ch<="\u06ff":
                width+=1.08
            else:
                width+=1
        widths.append(width)
    return max(widths)

def display_value(value, kind):
    """Estimate displayed width from the declared format; never change cell data."""
    if value is None:
        return ""
    if isinstance(value,(date,datetime)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value,(Real,Decimal)) and not isinstance(value,bool):
        if kind=="percent":
            return format(value,".2%")
        if kind=="integer":
            return format(value,",.0f")
        if kind in ("number","currency"):
            return format(value,",.3f")
    return str(value)

def wrapped_lines(value,width,*,font_pt=11):
    if width<=0 or font_pt<=0:
        raise ValueError("Positive width and font required")
    # Excel column units use the default font; reserve space for insets/filter controls.
    available=max(1,(width-2)*11/font_pt)
    lines=0
    for paragraph in str(value).split("\n"):
        used=0
        lines+=1
        for word in paragraph.split():
            w=visible_width(word)
            if w>available:
                if used:
                    lines+=1
                    used=0
                chunks=max(1,math.ceil(w/available))
                lines+=chunks-1
                used=w-(chunks-1)*available
            elif used and used+1+w>available:
                lines+=1
                used=w
            else:
                used+=w+(1 if used else 0)
    return max(1,lines)

@dataclass(frozen=True)
class ColumnFit:
    width: float
    header_height: float
    overflow: bool

def fit_column(header,samples=(),*,kind="text",density="compact",font_pt=11,
               header_pt=12,filter_button=True):
    if kind not in LIMITS or density not in ("compact","comfortable"):
        raise ValueError("Unknown column kind or density")
    if font_pt<=0 or header_pt<=0:
        raise ValueError("Positive font sizes required")
    low,high=LIMITS[kind]
    padding=4 if filter_button else 2
    # Header wraps rather than consuming the entire page. Body widths use the
    # longest supplied displayed value, bounded by the appropriate column role.
    values=[display_value(v,kind) for v in samples]
    header_width=visible_width(header)*header_pt/11+padding
    body_width=max((visible_width(v)*font_pt/11+2 for v in values),default=0)
    width=round(max(low,min(high,max(min(header_width,high),body_width))),1)
    lines=wrapped_lines(header,width-(2 if filter_button else 0),font_pt=header_pt)
    desired=lines*header_pt*1.4+7
    minimum=24 if density=="compact" else 28
    height=min(90,max(minimum,desired))
    # Do not claim clipping-free output for a very long header or body.
    overflow=desired>90 or any(visible_width(v)*font_pt/11+2>width for v in values)
    return ColumnFit(width,round(height,1),overflow)

def fit_row(values,widths,*,font_pt=11,density="compact",max_height=90):
    if len(values)!=len(widths) or density not in ("compact","comfortable") or font_pt<=0 or max_height<=0:
        raise ValueError("Invalid row sizing inputs")
    lines=max((wrapped_lines(v,w,font_pt=font_pt) for v,w in zip(values,widths) if v is not None),default=1)
    minimum=20 if density=="compact" else 24
    needed=max(minimum,lines*font_pt*1.4+5)
    return round(min(needed,max_height),1),needed>max_height

class NativeStyles:
    """One format cache per workbook. No per-cell format generation."""
    def __init__(self,workbook,theme,*,available_fonts=None):
        self.workbook=workbook
        self.theme=theme
        self.colors=theme["color"]
        self.locale=theme["context"]["locale"]
        self.density=theme["context"]["density"]
        self.rtl=self.locale!="en"
        self.cache={}
        fonts=theme["font"]
        preference=fonts["fa" if self.rtl else "en"]
        defaults={"title":"Tahoma" if self.rtl else "Calibri",
                  "body":"Tahoma" if self.rtl else "Calibri"}
        installed=None if available_fonts is None else {x.casefold() for x in available_fonts}
        self.fonts={}
        self.warnings=[]
        for role in ("title","body"):
            if installed is None:
                choice=defaults[role]
            else:
                choice=next((x for x in preference[role] if x.casefold() in installed),None)
                if choice is None:
                    choice=defaults[role]
                    self.warnings.append("No declared preferred "+role+" font; client fallback required.")
            self.fonts[role]=choice
        if installed is None:
            self.warnings.append("Font availability not verified; using common fallback fonts.")
        self.body_pt=fonts["bodyPt"]
        self.header_pt=fonts["headerPt"]

    def get(self,role,number=None):
        if number is not None and number not in NUMBER_FORMATS:
            raise ValueError("Unknown numeric format")
        k=(role,number)
        if k in self.cache:
            return self.cache[k]
        c=self.colors
        p={"font_name":self.fonts["body"],"font_size":self.body_pt,
           "font_color":c["text"],"valign":"vcenter",
           "align":"right" if self.rtl else "left"}
        if role in ("title","header"):
            p.update(bg_color=c["header"],font_color=c["headerText"],bold=True,text_wrap=True)
            if role=="title":
                p.update(font_name=self.fonts["title"],font_size=self.theme["font"]["titlePt"])
            else:
                p.update(font_size=self.header_pt,align="center",bottom=1,bottom_color=c["border"])
        elif role in ("section","label","total"):
            p.update(bg_color=c["surface"],bold=True,text_wrap=True,bottom=1,bottom_color=c["border"])
            if role=="total":
                p.update(top=1,top_color=c["border"])
        elif role=="input":
            p.update(bg_color=c["inputFill"],font_color=c["inputText"],locked=False)
        elif role=="calculated":
            p.update(bg_color=c["background"],locked=True)
        elif role=="note":
            p.update(font_color=c["mutedText"],text_wrap=True)
        elif role in ("success","warning","danger","unknown"):
            p.update(bg_color=c[role+"Fill"],font_color=c[role],bold=True,text_wrap=True)
        else:
            raise ValueError("Unknown format role")
        if number is not None:
            p["num_format"]=NUMBER_FORMATS[number]
            if number=="text":
                p["text_wrap"]=True
            else:
                p["align"]="center" if number in ("date","time","duration") else "right"
        self.cache[k]=self.workbook.add_format(p)
        return self.cache[k]
