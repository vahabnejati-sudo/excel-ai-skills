"""P01-C native layout blocks for NEW worksheets.

No network access, macros or modification of existing worksheets. Callers own
formula references, data and approved business definitions. Dimensions are
bounded estimates; Excel RTL and print rendering require visual acceptance.
"""
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
import math
from xlsxwriter.image import Image
from format_engine import fit_row

@dataclass(frozen=True)
class CardSlot:
    row: int
    col: int
    last_col: int

def card_slots(count, *, start_row=6, columns=4, block_cols=3, gutter=1):
    if type(count) is not int or not 0<=count<=24:
        raise ValueError("Card count must be 0..24; prefer fewer or a table")
    if not 1<=columns<=4 or block_cols<2 or not 0<=gutter<block_cols-1 or start_row<0:
        raise ValueError("Invalid card grid")
    return [CardSlot(start_row+(i//columns)*4,(i%columns)*block_cols,
                     (i%columns+1)*block_cols-gutter-1) for i in range(count)]

def approved_logo(theme, *, max_width=160, max_height=38):
    """Return local bytes and scale for an authorized PNG/JPEG, or None.
    Never follows remote URLs; missing/invalid approved assets fail explicitly.
    The theme resolver records approval metadata; caller authenticates identity.
    """
    name=theme.get("logo",{}).get("local_file")
    if not name:
        return None
    if not isinstance(name,str) or "://" in name or name.startswith(("//","\\\\")):
        raise ValueError("Logo must be a local asset")
    if not 0<max_width<=400 or not 0<max_height<=100:
        raise ValueError("Invalid logo bounds")
    p=Path(name)
    if p.suffix.lower() not in (".png",".jpg",".jpeg") or not p.is_file():
        raise ValueError("Approved local PNG/JPEG logo missing or unsupported")
    with p.open("rb") as f:
        raw=f.read(5*1024*1024+1)
    if len(raw)>5*1024*1024:
        raise ValueError("Logo exceeds 5 MiB")
    stream=BytesIO(raw)
    try:
        img=Image(stream)
        w,h=img.width,img.height
        dx,dy=img.x_dpi,img.y_dpi
        if img.image_type.lower() not in ("png","jpeg","jpg") or min(w,h,dx,dy)<=0 or max(w,h)>8192 or not all(math.isfinite(v) for v in (w,h,dx,dy)):
            raise ValueError("Unsupported logo dimensions or image type")
        # XlsxWriter uses 96/dpi when inserting. Fit the physical rendered size,
        # and compensate asymmetric DPI to preserve the pixel aspect ratio.
        scale=min(max_width/w,max_height/h,1)
        sx,sy=scale*dx/96,scale*dy/96
    except Exception as exc:
        raise ValueError("Invalid approved logo image") from exc
    stream.seek(0)
    return stream, sx, sy

def merge_text(sheet,r,c,last_r,last_c,text,fmt):
    """Literal text only, including strings beginning with '=' or a URL."""
    if r==last_r and c==last_c:
        sheet.write_string(r,c,str(text),fmt)
    else:
        sheet.merge_range(r,c,last_r,last_c,"",fmt)
        sheet.write_string(r,c,str(text),fmt)

def write_selector(sheet,row,col,options,selected,fmt):
    """Small native list selector; for longer lists use a validated range.
    Caller connects formulas to this cell. This does not simulate a filter.
    """
    if not isinstance(options,(list,tuple)) or not options or len(options)>50:
        raise ValueError("Use a source range for larger lists")
    if any(not isinstance(v,str) or not v or any(x in v for x in (",","\n","\r",'"')) for v in options):
        raise ValueError("Invalid inline selector item")
    if len(set(options))!=len(options) or selected not in options or len(",".join(options).encode("utf-16-le"))//2>255:
        raise ValueError("Invalid inline selector selection or length")
    sheet.write_string(row,col,selected,fmt)
    sheet.data_validation(row,col,row,col,{"validate":"list","source":list(options),
                          "error_type":"stop","ignore_blank":False})

class DashboardLayout:
    """Compact 12-column native layout, with independent card and header blocks."""
    def __init__(self,sheet,theme):
        self.sheet=sheet
        self.theme=theme
        self.density=theme["context"]["density"]
        self.column_pixels=78 if self.density=="compact" else 86
        self.gutter_pixels=14
        self.grid_pixels=4*(2*self.column_pixels+self.gutter_pixels)
        self.logo_embedded=False
        self.warnings=[]
    def configure(self):
        s=self.sheet
        for i in range(12):
            s.set_column_pixels(i,i,self.gutter_pixels if i%3==2 else self.column_pixels)
        s.set_default_row(18 if self.density=="compact" else 21)
        s.set_zoom(100)
        s.set_landscape();s.set_paper(9);s.fit_to_pages(1,1)
        s.set_margins(.3,.3,.35,.35)
        s.hide_gridlines(2)
        if self.theme["layout"]["rtl"]:
            s.right_to_left()
        s.set_tab_color(self.theme["color"]["header"])

    def header(self,title,metadata,title_fmt,meta_fmt,logo_fmt):
        s=self.sheet
        logo=approved_logo(self.theme,max_width=2*self.column_pixels-12,max_height=42)
        s.set_row(0,25);s.set_row(1,16)
        if logo is None:
            merge_text(s,0,0,1,11,title,title_fmt)
        else:
            merge_text(s,0,0,1,8,title,title_fmt)
            merge_text(s,0,9,1,11,"",logo_fmt)
            stream,sx,sy=logo
            rc=s.insert_image(0,9,"approved-logo",{"image_data":stream,"x_scale":sx,
                "y_scale":sy,"x_offset":6,"y_offset":5,"object_position":1,
                "description":self.theme["context"].get("owner") or "Logo"})
            if rc!=0:
                raise ValueError("Logo could not be embedded")
            self.logo_embedded=True
        merge_text(s,2,0,2,11,metadata,meta_fmt)
        h,overflow=fit_row([metadata],[self.grid_pixels/7],max_height=54,density=self.density)
        s.set_row(2,max(22,h))
        if overflow:
            self.warnings.append("Metadata requires visual review.")

    def card(self,slot,label,formula,label_fmt,value_fmt,cached="—"):
        s=self.sheet
        merge_text(s,slot.row,slot.col,slot.row+1,slot.last_col,label,label_fmt)
        merge_text(s,slot.row+2,slot.col,slot.row+2,slot.last_col,"",value_fmt)
        s.write_formula(slot.row+2,slot.col,formula,value_fmt,cached)
        # Each card row shares the greatest label height seen in the group.
        h,overflow=fit_row([label],[2*self.column_pixels/7],font_pt=10,
                           density=self.density,max_height=60)
        if not hasattr(self,"_label_heights"):
            self._label_heights={}
        h=max(32,h,self._label_heights.get(slot.row,0))
        self._label_heights[slot.row]=h
        s.set_row(slot.row,math.ceil(h/2))
        s.set_row(slot.row+1,math.ceil(h/2))
        s.set_row(slot.row+2,30 if self.density=="compact" else 34)
        s.set_row(slot.row+3,8)
        if overflow:
            self.warnings.append("Card label requires visual review.")

    def chart(self,chart,cell="A18",height=300):
        if not 180<=height<=500:
            raise ValueError("Chart height outside layout bounds")
        chart.set_size({"width":self.grid_pixels-12,"height":height})
        self.sheet.insert_chart(cell,chart,{"x_offset":4,"y_offset":4,"object_position":1})
