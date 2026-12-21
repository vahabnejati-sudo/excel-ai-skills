"""P01-A: deterministic workbook palette resolver; no network or workbook mutation.

The calling agent verifies public brand identity and supplies the evidence.
The resolver validates that record, not the authenticity of the website.
"""
import argparse
import hashlib
import json
import re
import unicodedata
from datetime import date
from pathlib import Path
from urllib.parse import urlsplit

ROOT = Path(__file__).resolve().parents[1]
HEX = re.compile(r"#[0-9a-fA-F]{6}")
ARCHETYPES = {
    "general": ("#243B53", "#35647D"),
    "production": ("#263746", "#426B82"),
    "food": ("#234B35", "#57865A"),
    "quality": ("#115E59", "#0D9488"),
    "finance": ("#172554", "#365486"),
    "sales": ("#653C50", "#A66C86"),
    "inventory": ("#34495E", "#457B8B"),
    "planning": ("#334155", "#536DA1"),
    "maintenance": ("#343B46", "#87602A"),
    "research": ("#374151", "#526E89"),
    "education": ("#33436B", "#695A90"),
    "personal": ("#40536C", "#577B75"),
    "environment": ("#365314", "#65A30D"),
    "print": ("#374151", "#64748B"),
}
ALIASES = {"pnl":"finance", "cost":"finance", "warehouse":"inventory",
           "equipment":"maintenance", "enterprise":"general", "laboratory":"quality"}
SEASONS = {"spring":"#86B875","summer":"#E6B94D","autumn":"#C47B45","winter":"#89ACCE"}
CATEGORY_COLORS = ("#176B87","#6B5295","#45733D","#986025",
                   "#A44A74","#3565A0","#675A48","#087D78")
SEMANTIC = {
    "actual":"#1D4ED8", "target":"#08756B", "limit":"#991B1B",
    "budget":"#475569", "forecast":"#7545A0", "previous":"#64748B",
    "overflow":"#B45309", "overflowFill":"#FFF3D6",
}
SERIES = {
    "actual":{"line":"solid","marker":"circle","label":"Actual","fa":"عملکرد"},
    "target":{"line":"dash","marker":"none","label":"Target","fa":"هدف"},
    "limit":{"line":"solid","marker":"none","label":"Limit","fa":"حد"},
    "budget":{"line":"long_dash","marker":"square","label":"Budget","fa":"بودجه"},
    "forecast":{"line":"dash_dot","marker":"diamond","label":"Forecast","fa":"پیش‌بینی"},
    "previous":{"line":"dot","marker":"triangle","label":"Previous","fa":"دوره قبل"},
    "overflow":{"line":"solid","marker":"break","label":"Shortened display","fa":"نمایش کوتاه‌شده"},
}
CONTRAST_PAIRS = {
    "headerText":"header", "text":"background", "mutedText":"surface",
    "inputText":"inputFill", "success":"successFill", "warning":"warningFill",
    "danger":"dangerFill", "unknown":"unknownFill", "overflow":"overflowFill",
    "accentText":"accentFill",
}
def color(value):
    if not isinstance(value,str) or not HEX.fullmatch(value):
        raise ValueError("Expected a six-digit #RRGGBB color")
    return value.upper()

def rgb(value):
    value=color(value)
    return tuple(int(value[i:i+2],16) for i in (1,3,5))

def luminance(value):
    def channel(n):
        n=n/255
        return n/12.92 if n<=0.04045 else ((n+0.055)/1.055)**2.4
    return sum(k*channel(n) for k,n in zip((.2126,.7152,.0722),rgb(value)))

def contrast(a,b):
    lo,hi=sorted((luminance(a),luminance(b)))
    return (hi+.05)/(lo+.05)

def mix(a,b,weight):
    if not 0<=weight<=1:
        raise ValueError("Blend weight must be between 0 and 1")
    return "#"+"".join(f"{round(x*(1-weight)+y*weight):02X}" for x,y in zip(rgb(a),rgb(b)))

def accessible_ink(ink,background,minimum=4.5):
    ink,background=color(ink),color(background)
    if contrast(ink,background)>=minimum:
        return ink
    # Choose the endpoint with higher contrast, then the smallest tested change.
    endpoint=max(("#000000","#FFFFFF"),key=lambda x:contrast(x,background))
    for step in range(1,101):
        candidate=mix(ink,endpoint,step/100)
        if contrast(candidate,background)>=minimum:
            return candidate
    raise ValueError("Contrast requirement cannot be met")

def https_url(value):
    if not isinstance(value,str):
        return False
    try:
        p=urlsplit(value)
        return p.scheme=="https" and bool(p.hostname) and not p.username and not p.password
    except ValueError:
        return False

def key(value):
    if not isinstance(value,str) or not value.strip():
        raise ValueError("Category must have a stable nonempty string identifier")
    # Do not case-fold or merge business identifiers; only canonical Unicode normalization.
    return unicodedata.normalize("NFC",value)

def category_color(identifier):
    digest=hashlib.sha256(key(identifier).encode("utf-8")).digest()
    return CATEGORY_COLORS[int.from_bytes(digest[:8],"big")%len(CATEGORY_COLORS)]

def resolve(request):
    if not isinstance(request,dict):
        raise ValueError("Design request must be an object")
    allowed={"archetype","locale","density","owner","product","machine","period",
             "audience","season","brand","categories","category_overrides"}
    if set(request)-allowed:
        raise ValueError("Unknown design request field")
    for field in ("owner","product","machine","period","audience"):
        if field in request and not isinstance(request[field],str):
            raise ValueError(field+" must be text")
    kind=request.get("archetype","general")
    if not isinstance(kind,str):
        raise ValueError("Invalid archetype")
    kind=ALIASES.get(kind,kind)
    if kind not in ARCHETYPES:
        raise ValueError("Unknown archetype; choose general explicitly for other tasks")
    locale=request.get("locale","fa")
    density=request.get("density","compact")
    if locale not in ("fa","en","bilingual") or density not in ("compact","comfortable"):
        raise ValueError("Unsupported locale or density")
    season=request.get("season")
    if season is not None and season not in SEASONS:
        raise ValueError("Invalid season")
    primary,secondary=ARCHETYPES[kind]
    brand=request.get("brand",{})
    if not isinstance(brand,dict):
        raise ValueError("Brand must be an object")
    allowed_brand={"kind","primary","secondary","source_url","source_file","access_date",
                   "logo_file","logo_permitted"}
    if set(brand)-allowed_brand:
        raise ValueError("Unknown brand field")
    provenance=brand.get("kind","unverified")
    if provenance not in ("unverified","user_selected","user_approved","official_guide","website_inferred"):
        raise ValueError("Unsupported provenance")
    warnings=[]
    if provenance in ("official_guide","website_inferred"):
        if not request.get("owner","").strip() or not https_url(brand.get("source_url")):
            raise ValueError("Owner and HTTPS source required for web-derived identity")
        try:
            stamp=brand["access_date"]
            if not re.fullmatch(r"\d{4}-\d{2}-\d{2}",stamp):
                raise ValueError()
            date.fromisoformat(stamp)
        except (ValueError,TypeError,KeyError):
            raise ValueError("A valid ISO access date is required") from None
    if provenance=="user_approved" and not request.get("owner","").strip():
        raise ValueError("Owner required for approved brand identity")
    if "logo_permitted" in brand and type(brand["logo_permitted"]) is not bool:
        raise ValueError("Logo permission must be boolean")
    for field in ("primary","secondary"):
        if field in brand:
            color(brand[field])
    if provenance!="unverified":
        if "primary" not in brand:
            raise ValueError("Explicit primary color required")
        primary=color(brand["primary"])
        secondary=color(brand.get("secondary",secondary))
    elif brand:
        warnings.append("Unverified brand colors ignored; context palette used.")
    logo=None
    if brand.get("logo_file"):
        path=brand["logo_file"]
        # Metadata only; file availability and safe embedding belong to P01-C.
        if not isinstance(path,str) or not path.strip() or "://" in path or path.startswith(("//","\\\\")):
            raise ValueError("Logo must be a supplied local asset, not a remote URL")
        if provenance in ("user_approved","official_guide","website_inferred") and brand.get("logo_permitted") is True:
            logo=path
        else:
            warnings.append("Logo not authorized; use owner text only.")
    base=json.loads((ROOT/"assets/design-tokens.json").read_text(encoding="utf-8"))
    colors=dict(base["color"])
    colors.update(SEMANTIC)
    colors["header"]=primary
    colors["headerText"]=max(("#FFFFFF","#172B4D","#000000"),key=lambda x:contrast(x,primary))
    colors["accent"]=secondary
    colors["accentFill"]=mix(secondary,"#FFFFFF",.91)
    colors["accentText"]=accessible_ink(secondary,colors["accentFill"])
    colors["seasonAccent"]=SEASONS[season] if season else secondary
    if colors["accentText"]!=secondary:
        warnings.append("Secondary color adapted for readable text.")
    if colors["headerText"]!="#FFFFFF":
        warnings.append("Dark header text selected for contrast on light brand color.")
    ratios={fg:round(contrast(colors[fg],colors[bg]),3) for fg,bg in CONTRAST_PAIRS.items()}
    if any(contrast(colors[fg],colors[bg])<4.5 for fg,bg in CONTRAST_PAIRS.items()):
        raise ValueError("Palette failed text contrast gate")
    for role in SERIES:
        if contrast(colors[role],colors["background"])<3:
            raise ValueError("Analytical series failed contrast gate: "+role)
    categories=request.get("categories",[])
    overrides=request.get("category_overrides",{})
    if not isinstance(categories,list) or not isinstance(overrides,dict):
        raise ValueError("Categories must be a list and overrides an object")
    ids=[key(v) for v in categories]
    if len(set(ids))!=len(ids):
        raise ValueError("Duplicate category identifier")
    overrides={key(k):color(v) for k,v in overrides.items()}
    if any(contrast(v,colors["background"])<3 for v in overrides.values()):
        raise ValueError("Category override lacks contrast against background")
    mapping={k:overrides.get(k,category_color(k)) for k in sorted(ids)}
    collisions=len(set(mapping.values()))<len(mapping)
    if collisions:
        warnings.append("Category colors repeat; use direct labels or distinct patterns, not color alone.")
    return {
        "context":{"archetype":kind,"locale":locale,"density":density,
                   **{k:request[k] for k in ("owner","product","machine","period","audience","season") if k in request}},
        "provenance":{"kind":provenance,"source_url":brand.get("source_url"),
                      "source_file":brand.get("source_file"),"access_date":brand.get("access_date"),
                      "identity_verified_by_resolver":False,
                      "fallback":provenance=="unverified","primary":primary,"secondary":secondary},
        "logo":{"local_file":logo,"embedded":False},
        "color":colors,"font":base["font"],
        "layout":{**base["layout"],"density":density,"rtl":locale!="en"},
        "series":SERIES,"categories":mapping,"category_collision":collisions,
        "contrast":ratios,"warnings":warnings,
    }

if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("request",type=Path,help="JSON design request")
    args=parser.parse_args()
    print(json.dumps(resolve(json.loads(args.request.read_text(encoding="utf-8"))),
                     ensure_ascii=False,indent=2))
