import streamlit as st
import requests
import json
import base64
import re
import io
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

# ── Page config ───────────────────────────────────────────────
st.set_page_config(
    page_title="PDF → Academic Slides · AI",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@700;800&family=DM+Sans:wght@300;400;500&display=swap');
html,body,[class*=css]{font-family:'DM Sans',sans-serif;background:#0a0a0f !important;color:#e8e0d8 !important;}
.stApp{background:#0a0a0f !important;}
section[data-testid=stSidebar]{background:#07070d !important;border-right:1px solid #1a1a2e;}
section[data-testid=stSidebar] *{color:#aaa !important;}
.hero{background:linear-gradient(135deg,#0d1117 0%,#161b22 50%,#0d1117 100%);
  border-radius:16px;padding:2.5rem 2rem;margin-bottom:1.5rem;text-align:center;border:1px solid #30363d;}
.hero h1{font-family:'Syne',sans-serif;font-size:2.2rem;font-weight:800;color:#fff;margin:0 0 .4rem;}
.hero p{font-size:.95rem;color:#8b949e;margin:0;}
.step-card{background:#161b22;border:1px solid #30363d;border-radius:12px;padding:1.1rem 1.3rem;margin-bottom:.7rem;}
.progress-bar{background:#161b22;border-radius:8px;height:5px;overflow:hidden;margin:.5rem 0;}
.progress-fill{height:100%;border-radius:8px;background:linear-gradient(90deg,#58a6ff,#3fb950);transition:width .4s ease;}
.slide-preview{background:#161b22;border:1px solid #30363d;border-radius:8px;padding:.8rem;margin-bottom:.5rem;}
.slide-num{font-size:.68rem;font-weight:700;color:#58a6ff;text-transform:uppercase;letter-spacing:.1em;margin-bottom:.25rem;}
.slide-title-prev{font-size:.9rem;font-weight:600;color:#f0f6fc;margin-bottom:.25rem;}
.slide-type-badge{display:inline-block;font-size:.65rem;padding:1px 7px;border-radius:10px;
  background:#1f2937;color:#58a6ff;border:1px solid #30363d;margin-left:6px;vertical-align:middle;}
.slide-bullets{color:#8b949e;font-size:.76rem;line-height:1.6;}
.success-box{background:#0d1117;border:1px solid #238636;border-radius:12px;padding:1.5rem;text-align:center;}
.success-title{font-family:'Syne',sans-serif;font-size:1.3rem;font-weight:700;color:#3fb950;}
.success-sub{font-size:.82rem;color:#8b949e;margin-top:.3rem;}
.api-box{background:#0d1117;border:1px solid #1f6feb;border-radius:10px;padding:.9rem;
  margin-bottom:.8rem;font-size:.81rem;color:#8b949e;line-height:1.75;}
.info-tag{background:#1f2937;border:1px solid #30363d;border-radius:6px;
  padding:.5rem .8rem;font-size:.78rem;color:#8b949e;margin-bottom:.5rem;}
#MainMenu,footer,header{visibility:hidden;}
</style>
""", unsafe_allow_html=True)

# ── Theme definitions ─────────────────────────────────────────
THEMES = {
    "Academic Dark":      {"bg":(15,23,42),   "title_bg":(30,41,59),  "accent":(96,165,250),  "text":(248,250,252), "sub":(148,163,184), "box":(30,41,59)},
    "University Blue":    {"bg":(10,25,60),    "title_bg":(15,40,90),  "accent":(59,130,246),  "text":(255,255,255), "sub":(147,197,253),  "box":(20,50,100)},
    "Forest Research":    {"bg":(10,26,10),    "title_bg":(20,46,20),  "accent":(74,222,128),  "text":(240,253,244), "sub":(134,239,172),  "box":(20,50,20)},
    "Executive White":    {"bg":(255,255,255), "title_bg":(241,245,249),"accent":(37,99,235),  "text":(15,23,42),   "sub":(100,116,139), "box":(248,250,252)},
    "Crimson Academic":   {"bg":(20,5,5),      "title_bg":(40,10,10),  "accent":(239,68,68),   "text":(254,242,242), "sub":(252,165,165),  "box":(40,10,10)},
    "Slate Professional": {"bg":(15,23,42),    "title_bg":(30,41,59),  "accent":(168,85,247),  "text":(248,250,252), "sub":(196,181,253),  "box":(30,41,59)},
}

def rgb(t): return RGBColor(t[0], t[1], t[2])

# ── Gemini API ────────────────────────────────────────────────
def call_gemini(api_key, pdf_b64, prompt):
    MODELS = [
        "gemini-2.5-flash",
        "gemini-2.0-flash",
        "gemini-2.5-flash-preview-05-20",
        "gemini-2.0-flash-lite",
        "gemini-1.5-flash-latest",
    ]
    last_error = ""
    for model in MODELS:
        url = (
            "https://generativelanguage.googleapis.com/v1beta/models/"
            f"{model}:generateContent?key={api_key}"
        )
        body = {
            "contents": [{
                "parts": [
                    {"inline_data": {"mime_type":"application/pdf","data":pdf_b64}},
                    {"text": prompt}
                ]
            }],
            "generationConfig": {"temperature":0.2, "maxOutputTokens":8192}
        }
        try:
            resp = requests.post(url, json=body, timeout=90)
        except requests.exceptions.Timeout:
            raise ValueError("Request timed out. Try a smaller PDF.")
        except requests.exceptions.ConnectionError:
            raise ValueError("No internet connection.")

        if resp.status_code == 200:
            data = resp.json()
            try:
                return data["candidates"][0]["content"]["parts"][0]["text"]
            except (KeyError, IndexError):
                raise ValueError(f"Unexpected response: {str(data)[:200]}")
        elif resp.status_code == 404:
            last_error = resp.text; continue
        elif resp.status_code == 403:
            raise ValueError("Invalid API key. Get your free key at aistudio.google.com/app/apikey")
        elif resp.status_code == 429:
            raise ValueError("Rate limit. Wait 1 minute and try again.")
        else:
            raise ValueError(f"API error {resp.status_code}: {resp.text[:200]}")
    raise ValueError(f"No Gemini model available. {last_error[:150]}")

# ── python-pptx helpers ───────────────────────────────────────
W  = Inches(13.33)   # widescreen width
H  = Inches(7.5)     # widescreen height

def new_prs():
    prs = Presentation()
    prs.slide_width  = W
    prs.slide_height = H
    return prs

def blank_slide(prs):
    layout = prs.slide_layouts[6]  # blank
    return prs.slides.add_slide(layout)

def fill_bg(slide, color_rgb):
    from pptx.oxml.ns import qn
    from lxml import etree
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color_rgb

def add_rect(slide, x, y, w, h, fill_color, line_color=None, line_width=0):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Inches(x), Inches(y), Inches(w), Inches(h)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color and line_width > 0:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_width)
    else:
        shape.line.fill.background()
    return shape

def add_text_box(slide, text, x, y, w, h,
                 font_size=18, bold=False, italic=False,
                 color=(255,255,255), align=PP_ALIGN.LEFT,
                 font_name="Calibri", wrap=True):
    txBox = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    txBox.word_wrap = wrap
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor(color[0], color[1], color[2])
    run.font.name = font_name
    return txBox

def add_rich_text(slide, items, x, y, w, h,
                  base_size=16, color=(200,210,220),
                  font_name="Calibri"):
    """items = list of dicts: {text, bold, italic, size, color, bullet, indent}"""
    txBox = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    txBox.word_wrap = True
    tf = txBox.text_frame
    tf.word_wrap = True

    first = True
    for item in items:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()

        p.space_after = Pt(4)
        indent = item.get("indent", 0)
        p.level = indent

        run = p.add_run()
        bullet = item.get("bullet", "")
        run.text = (bullet + " " if bullet else "") + item.get("text","")
        run.font.size    = Pt(item.get("size", base_size))
        run.font.bold    = item.get("bold",   False)
        run.font.italic  = item.get("italic", False)
        run.font.name    = item.get("font",   font_name)
        c = item.get("color", color)
        run.font.color.rgb = RGBColor(c[0], c[1], c[2])

    return txBox

# ── Slide builders ────────────────────────────────────────────

def build_title_slide(prs, s, theme):
    slide = blank_slide(prs)
    fill_bg(slide, rgb(theme["bg"]))
    # Left accent bar
    add_rect(slide, 0, 0, 0.22, 7.5, rgb(theme["accent"]))
    # Title
    add_text_box(slide, s.get("title",""), 0.5, 1.2, 12.3, 2.2,
                 font_size=44, bold=True, color=theme["text"],
                 font_name="Georgia", align=PP_ALIGN.LEFT)
    # Subtitle
    add_text_box(slide, s.get("subtitle",""), 0.5, 3.5, 12.3, 0.9,
                 font_size=22, color=theme["sub"],
                 font_name="Calibri", align=PP_ALIGN.LEFT)
    # Author / course
    add_text_box(slide, s.get("body",""), 0.5, 4.6, 12.3, 0.6,
                 font_size=16, italic=True, color=theme["sub"],
                 align=PP_ALIGN.LEFT)
    # Bottom bar
    add_rect(slide, 0.5, 6.9, 4.0, 0.06, rgb(theme["accent"]))

def build_bullets_slide(prs, s, theme):
    slide = blank_slide(prs)
    fill_bg(slide, rgb(theme["bg"]))
    # Top accent
    add_rect(slide, 0, 0, 13.33, 0.14, rgb(theme["accent"]))
    # Title bar
    add_rect(slide, 0.4, 0.22, 12.53, 0.88, rgb(theme["title_bg"]))
    add_text_box(slide, s.get("title",""), 0.55, 0.24, 12.2, 0.84,
                 font_size=26, bold=True, color=theme["text"],
                 font_name="Georgia", align=PP_ALIGN.LEFT)
    # Bullets
    bullets = s.get("bullets",[])
    items = []
    for b in bullets:
        items.append({
            "text": b, "bullet": "▸", "bold": False,
            "size": 18, "color": theme["sub"]
        })
    add_rich_text(slide, items, 0.6, 1.28, 12.2, 5.8, color=theme["sub"])

def build_lecture_slide(prs, s, theme):
    """University lecture style — theory + example + formula."""
    slide = blank_slide(prs)
    fill_bg(slide, rgb(theme["bg"]))
    add_rect(slide, 0, 0, 13.33, 0.14, rgb(theme["accent"]))
    add_rect(slide, 0.4, 0.22, 12.53, 0.88, rgb(theme["title_bg"]))
    add_text_box(slide, s.get("title",""), 0.55, 0.24, 12.2, 0.84,
                 font_size=26, bold=True, color=theme["text"],
                 font_name="Georgia")

    items = []
    # Theory section
    if s.get("theory"):
        items.append({"text":"📖  THEORY", "bold":True, "size":14,
                      "color":theme["accent"]})
        items.append({"text": s["theory"], "size":16, "color":theme["sub"]})
        items.append({"text":"", "size":8, "color":theme["sub"]})

    # Formula section
    if s.get("formula"):
        items.append({"text":"📐  FORMULA", "bold":True, "size":14,
                      "color":theme["accent"]})
        items.append({"text": s["formula"], "size":17, "bold":True,
                      "font":"Courier New", "color":theme["text"]})
        items.append({"text":"", "size":8, "color":theme["sub"]})

    # Where (variable definitions)
    if s.get("where"):
        items.append({"text":"     " + s["where"], "size":14,
                      "italic":True, "color":theme["sub"]})
        items.append({"text":"", "size":8, "color":theme["sub"]})

    # Example section
    if s.get("example"):
        items.append({"text":"✏️  EXAMPLE", "bold":True, "size":14,
                      "color":theme["accent"]})
        items.append({"text": s["example"], "size":15, "color":theme["sub"]})
        items.append({"text":"", "size":8, "color":theme["sub"]})

    # Calculation / solution
    if s.get("calculation"):
        items.append({"text":"🔢  CALCULATION", "bold":True, "size":14,
                      "color":theme["accent"]})
        for line in s["calculation"].split("\n"):
            items.append({"text": line.strip(), "size":15,
                          "font":"Courier New", "color":theme["text"]})

    add_rich_text(slide, items, 0.6, 1.25, 12.2, 6.0, color=theme["sub"])

def build_formula_slide(prs, s, theme):
    """Pure formula/equation slide."""
    slide = blank_slide(prs)
    fill_bg(slide, rgb(theme["bg"]))
    add_rect(slide, 0, 0, 13.33, 0.14, rgb(theme["accent"]))
    add_rect(slide, 0.4, 0.22, 12.53, 0.88, rgb(theme["title_bg"]))
    add_text_box(slide, s.get("title",""), 0.55, 0.24, 12.2, 0.84,
                 font_size=26, bold=True, color=theme["text"], font_name="Georgia")

    # Formula box
    formula = s.get("formula","")
    add_rect(slide, 1.5, 1.3, 10.3, 1.4, rgb(theme["title_bg"]),
             rgb(theme["accent"]), 1.5)
    add_text_box(slide, formula, 1.7, 1.35, 9.9, 1.3,
                 font_size=28, bold=True, color=theme["text"],
                 font_name="Courier New", align=PP_ALIGN.CENTER)

    items = []
    if s.get("where"):
        items.append({"text":"Where:", "bold":True, "size":15, "color":theme["accent"]})
        for line in s["where"].split(","):
            items.append({"text":"  " + line.strip(), "size":15,
                          "color":theme["sub"], "bullet":"•"})
        items.append({"text":"", "size":8, "color":theme["sub"]})

    if s.get("example"):
        items.append({"text":"Worked Example:", "bold":True, "size":15,
                      "color":theme["accent"]})
        items.append({"text": s["example"], "size":15, "color":theme["sub"]})

    if s.get("calculation"):
        items.append({"text":"", "size":6, "color":theme["sub"]})
        items.append({"text":"Solution:", "bold":True, "size":15, "color":theme["accent"]})
        for line in s["calculation"].split("\n"):
            items.append({"text": line.strip(), "size":15,
                          "font":"Courier New", "color":theme["text"]})

    if items:
        add_rich_text(slide, items, 0.6, 2.85, 12.2, 4.4, color=theme["sub"])

def build_two_col_slide(prs, s, theme):
    slide = blank_slide(prs)
    fill_bg(slide, rgb(theme["bg"]))
    add_rect(slide, 0, 0, 13.33, 0.14, rgb(theme["accent"]))
    add_rect(slide, 0.4, 0.22, 12.53, 0.75, rgb(theme["title_bg"]))
    add_text_box(slide, s.get("title",""), 0.55, 0.24, 12.2, 0.72,
                 font_size=24, bold=True, color=theme["text"], font_name="Georgia")

    # Left card
    add_rect(slide, 0.35, 1.1, 6.1, 5.9, rgb(theme["box"]),
             rgb(theme["accent"]), 0.8)
    add_rect(slide, 0.35, 1.1, 6.1, 0.5, rgb(theme["accent"]))
    add_text_box(slide, s.get("left_title",""), 0.45, 1.12, 5.9, 0.46,
                 font_size=14, bold=True, color=(255,255,255), align=PP_ALIGN.CENTER)
    lp = s.get("left_points",[])
    l_items = [{"text":b,"bullet":"▸","size":15,"color":theme["sub"]} for b in lp]
    add_rich_text(slide, l_items, 0.45, 1.68, 5.9, 5.2, color=theme["sub"])

    # Right card
    add_rect(slide, 6.85, 1.1, 6.1, 5.9, rgb(theme["box"]),
             rgb(theme["accent"]), 0.8)
    add_rect(slide, 6.85, 1.1, 6.1, 0.5, rgb(theme["accent"]))
    add_text_box(slide, s.get("right_title",""), 6.95, 1.12, 5.9, 0.46,
                 font_size=14, bold=True, color=(255,255,255), align=PP_ALIGN.CENTER)
    rp = s.get("right_points",[])
    r_items = [{"text":b,"bullet":"▸","size":15,"color":theme["sub"]} for b in rp]
    add_rich_text(slide, r_items, 6.95, 1.68, 5.9, 5.2, color=theme["sub"])

def build_stat_slide(prs, s, theme):
    slide = blank_slide(prs)
    fill_bg(slide, rgb(theme["bg"]))
    add_rect(slide, 0, 0, 13.33, 0.14, rgb(theme["accent"]))
    add_rect(slide, 0.4, 0.22, 12.53, 0.88, rgb(theme["title_bg"]))
    add_text_box(slide, s.get("title",""), 0.55, 0.24, 12.2, 0.84,
                 font_size=26, bold=True, color=theme["text"], font_name="Georgia")

    stats = s.get("stats",[])
    xpos  = [0.4, 4.65, 8.9] if len(stats) >= 3 else [0.4, 6.5]
    ww    = 3.9 if len(stats) >= 3 else 5.8

    for i, st_item in enumerate(stats[:3]):
        if i >= len(xpos): break
        xp = xpos[i]
        add_rect(slide, xp, 1.3, ww, 3.5, rgb(theme["box"]), rgb(theme["accent"]), 0.8)
        add_rect(slide, xp, 1.3, ww, 0.14, rgb(theme["accent"]))
        add_text_box(slide, st_item.get("value",""), xp+0.1, 1.65, ww-0.2, 1.4,
                     font_size=52, bold=True, color=theme["accent"],
                     font_name="Georgia", align=PP_ALIGN.CENTER)
        add_text_box(slide, st_item.get("label",""), xp+0.1, 3.1, ww-0.2, 0.6,
                     font_size=14, color=theme["sub"],
                     align=PP_ALIGN.CENTER)
        if st_item.get("note"):
            add_text_box(slide, st_item["note"], xp+0.1, 3.7, ww-0.2, 0.7,
                         font_size=12, italic=True, color=theme["sub"],
                         align=PP_ALIGN.CENTER)

    if s.get("body"):
        add_text_box(slide, s["body"], 0.5, 5.1, 12.3, 1.1,
                     font_size=14, italic=True, color=theme["sub"])

def build_table_slide(prs, s, theme):
    slide = blank_slide(prs)
    fill_bg(slide, rgb(theme["bg"]))
    add_rect(slide, 0, 0, 13.33, 0.14, rgb(theme["accent"]))
    add_rect(slide, 0.4, 0.22, 12.53, 0.88, rgb(theme["title_bg"]))
    add_text_box(slide, s.get("title",""), 0.55, 0.24, 12.2, 0.84,
                 font_size=26, bold=True, color=theme["text"], font_name="Georgia")

    headers = s.get("headers",[])
    rows    = s.get("rows",[])
    if not headers or not rows:
        add_text_box(slide, "No table data", 0.5, 1.5, 12.0, 1.0,
                     font_size=16, color=theme["sub"])
        return

    from pptx.util import Inches, Pt
    cols   = len(headers)
    nrows  = len(rows) + 1
    tbl_w  = Inches(12.3)
    tbl_h  = Inches(min(5.5, nrows * 0.55))
    left   = Inches(0.5)
    top    = Inches(1.3)

    table_shape = slide.shapes.add_table(nrows, cols, left, top, tbl_w, tbl_h).table

    # Header row
    for ci, hdr in enumerate(headers):
        cell = table_shape.cell(0, ci)
        cell.text = hdr
        cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(theme["accent"])
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.runs[0] if p.runs else p.add_run()
        run.font.bold  = True
        run.font.size  = Pt(14)
        run.font.color.rgb = RGBColor(255,255,255)

    # Data rows
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row[:cols]):
            cell = table_shape.cell(ri+1, ci)
            cell.text = str(val)
            cell.fill.solid()
            bg_c = theme["box"] if ri%2==0 else theme["title_bg"]
            cell.fill.fore_color.rgb = rgb(bg_c)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            run = p.runs[0] if p.runs else p.add_run()
            run.font.size  = Pt(13)
            run.font.color.rgb = rgb(theme["sub"])

def build_quote_slide(prs, s, theme):
    slide = blank_slide(prs)
    fill_bg(slide, rgb(theme["bg"]))
    add_rect(slide, 0, 0, 0.22, 7.5, rgb(theme["accent"]))
    add_text_box(slide, "\u201C", 0.4, 0.3, 2.5, 2.0,
                 font_size=100, bold=True, color=theme["accent"],
                 font_name="Georgia")
    add_text_box(slide, s.get("body", s.get("quote","")),
                 0.9, 1.1, 11.8, 4.0,
                 font_size=24, italic=True, color=theme["text"],
                 font_name="Georgia")
    author = s.get("author","")
    if author:
        add_text_box(slide, f"\u2014 {author}", 0.9, 5.3, 11.8, 0.7,
                     font_size=16, color=theme["sub"])

def build_conclusion_slide(prs, s, theme):
    slide = blank_slide(prs)
    fill_bg(slide, rgb(theme["bg"]))
    add_rect(slide, 0, 0, 13.33, 0.14, rgb(theme["accent"]))
    add_rect(slide, 0, 7.36, 13.33, 0.14, rgb(theme["accent"]))
    add_rect(slide, 0.4, 0.22, 12.53, 0.88, rgb(theme["title_bg"]))
    add_text_box(slide, s.get("title","Key Takeaways"), 0.55, 0.24, 12.2, 0.84,
                 font_size=28, bold=True, color=theme["text"], font_name="Georgia")

    add_rect(slide, 0.4, 1.2, 12.53, 5.9, rgb(theme["box"]),
             rgb(theme["accent"]), 0.8)
    bullets = s.get("bullets",[])
    items   = []
    for b in bullets:
        items.append({"text":b, "bullet":"✓", "size":17,
                      "color":theme["sub"], "bold":False})
        items.append({"text":"", "size":6, "color":theme["sub"]})
    add_rich_text(slide, items, 0.7, 1.35, 12.0, 5.6, color=theme["sub"])

def build_slide(prs, s, theme):
    t = s.get("type","bullets")
    if   t == "title":       build_title_slide(prs, s, theme)
    elif t == "lecture":     build_lecture_slide(prs, s, theme)
    elif t == "formula":     build_formula_slide(prs, s, theme)
    elif t == "two_col":     build_two_col_slide(prs, s, theme)
    elif t == "stat_callout":build_stat_slide(prs, s, theme)
    elif t == "table":       build_table_slide(prs, s, theme)
    elif t == "quote":       build_quote_slide(prs, s, theme)
    elif t == "conclusion":  build_conclusion_slide(prs, s, theme)
    else:                    build_bullets_slide(prs, s, theme)

# ── UI ────────────────────────────────────────────────────────
st.markdown("""
<div class="hero">
  <h1>🎓 PDF → Academic Slides</h1>
  <p>University-quality presentations · Formulas · Examples · Calculations · Tables · Real content from your PDF</p>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.markdown("### 🔑 Google Gemini API Key")
    st.markdown("""
    <div class="api-box">
        <b style="color:#f0f6fc">Get FREE key (2 min):</b><br>
        1. <a href="https://aistudio.google.com/app/apikey"
           target="_blank" style="color:#58a6ff">aistudio.google.com/app/apikey</a><br>
        2. Sign in with Google<br>
        3. Click <b style="color:#f0f6fc">Create API Key</b><br>
        4. Paste below<br><br>
        ✅ Free · No credit card needed
    </div>
    """, unsafe_allow_html=True)
    api_key = st.text_input("", type="password", placeholder="AIzaSy...", label_visibility="collapsed")
    st.markdown("---")
    st.markdown("### 🎨 Theme")
    selected_theme = st.selectbox("", list(THEMES.keys()), label_visibility="collapsed")
    st.markdown("---")
    st.markdown("### ⚙️ Settings")
    num_slides      = st.slider("Number of slides", 8, 25, 14)
    pres_style      = st.selectbox("Presentation style", [
        "University Lecture", "Research Paper Summary",
        "Technical Report", "Business Analysis", "Executive Summary"
    ])
    custom_focus    = st.text_input("Focus topic (optional)", placeholder="e.g. equations, methodology...")
    incl_formulas   = st.checkbox("Extract formulas & equations", value=True)
    incl_examples   = st.checkbox("Include worked examples",       value=True)
    incl_tables     = st.checkbox("Extract tables & data",         value=True)
    incl_conclusion = st.checkbox("Summary / conclusion slide",    value=True)

col1, col2 = st.columns([1.2, 1])
with col1:
    st.markdown("### 📤 Upload PDF")
    uploaded = st.file_uploader("", type=["pdf"], label_visibility="collapsed")
    if uploaded:
        kb = len(uploaded.getvalue()) // 1024
        st.markdown(f"""
        <div class="step-card">
          <div style="font-size:1.3rem;color:#3fb950">✓</div>
          <div style="font-weight:600;color:#f0f6fc">{uploaded.name}</div>
          <div style="font-size:.8rem;color:#8b949e">{kb} KB · Ready to convert</div>
        </div>""", unsafe_allow_html=True)

with col2:
    st.markdown("### 📊 Slide outline")
    preview_box = st.empty()
    preview_box.markdown("""
    <div style="background:#161b22;border:1px dashed #30363d;border-radius:12px;
                padding:3rem 2rem;text-align:center;color:#8b949e;font-size:.9rem">
        <div style="font-size:3rem;margin-bottom:.8rem">🎓</div>
        Upload a PDF and click Generate
    </div>""", unsafe_allow_html=True)

st.markdown("---")
_, btn_col, _ = st.columns([1, 2, 1])
with btn_col:
    generate = st.button("✨  Generate Academic Slides", use_container_width=True, type="primary")

if generate:
    if not api_key:
        st.error("Please enter your Google Gemini API key in the sidebar. Free at aistudio.google.com/app/apikey")
        st.stop()
    if not uploaded:
        st.error("Please upload a PDF file.")
        st.stop()

    theme     = THEMES[selected_theme]
    status_el = st.empty()
    prog_el   = st.empty()

    def show_progress(msg, pct):
        status_el.markdown(
            f'<div style="text-align:center;font-size:.9rem;color:#8b949e;margin:.5rem 0">{msg}</div>',
            unsafe_allow_html=True)
        prog_el.markdown(
            f'<div class="progress-bar"><div class="progress-fill" style="width:{pct}%"></div></div>',
            unsafe_allow_html=True)

    raw_text = ""
    try:
        show_progress("📖 Reading PDF…", 8)
        pdf_b64 = base64.standard_b64encode(uploaded.getvalue()).decode()

        show_progress("🧠 Gemini AI reading document like a professor…", 22)

        prompt = f"""You are a brilliant university professor and expert slide designer.
Read this entire PDF document with deep academic understanding.
Create a {num_slides}-slide {pres_style} presentation plan.

CRITICAL RULES:
- Extract ONLY real content from the PDF. Never invent anything.
- Act as a university lecturer — be precise, academic, and educational.
- For every concept: provide theory, then formula (if any), then a worked example.
- Extract ALL formulas, equations, and mathematical expressions EXACTLY as written.
- Extract ALL numerical examples and calculations step by step.
- Extract ALL tables with their exact data.
- Use proper academic language and structure.
{"- Extract every formula and equation found." if incl_formulas else ""}
{"- Include worked examples with step-by-step calculations." if incl_examples else ""}
{"- Extract all tables with headers and rows." if incl_tables else ""}
{"- Final slide must be key takeaways and conclusions." if incl_conclusion else ""}
{"- Focus especially on: " + custom_focus if custom_focus else ""}

Return ONLY valid JSON. No markdown. No explanation. Raw JSON only:
{{
  "title": "exact document title",
  "subtitle": "course/subject name if found",
  "author": "author or institution if found",
  "slides": [
    {{
      "slide_num": 1,
      "type": "title",
      "title": "...",
      "subtitle": "...",
      "body": "Author · Institution · Year"
    }},
    {{
      "slide_num": 2,
      "type": "bullets",
      "title": "Slide title",
      "bullets": ["Key point 1 with specific detail","Key point 2","Key point 3","Key point 4","Key point 5"]
    }},
    {{
      "slide_num": 3,
      "type": "lecture",
      "title": "Concept name",
      "theory": "Clear explanation of the concept from the PDF.",
      "formula": "F = ma  or  E = mc^2  (exact formula from PDF)",
      "where": "F = force in Newtons, m = mass in kg, a = acceleration in m/s^2",
      "example": "Given: mass = 5 kg, acceleration = 3 m/s^2. Find: Force.",
      "calculation": "F = m x a\\nF = 5 x 3\\nF = 15 N"
    }},
    {{
      "slide_num": 4,
      "type": "formula",
      "title": "Formula/Equation name",
      "formula": "exact formula here",
      "where": "variable1 = description, variable2 = description",
      "example": "A specific numerical example from the document",
      "calculation": "Step 1: ...\\nStep 2: ...\\nResult: ..."
    }},
    {{
      "slide_num": 5,
      "type": "two_col",
      "title": "Comparison title",
      "left_title": "Left heading",
      "left_points": ["Point 1","Point 2","Point 3","Point 4"],
      "right_title": "Right heading",
      "right_points": ["Point A","Point B","Point C","Point D"]
    }},
    {{
      "slide_num": 6,
      "type": "stat_callout",
      "title": "Key Statistics",
      "stats": [
        {{"value":"87%","label":"Metric name","note":"Context"}},
        {{"value":"$2.4M","label":"Metric name","note":"Context"}},
        {{"value":"3.14","label":"Metric name","note":"Context"}}
      ],
      "body": "Source and context from document"
    }},
    {{
      "slide_num": 7,
      "type": "table",
      "title": "Table title",
      "headers": ["Column1","Column2","Column3","Column4"],
      "rows": [
        ["val1","val2","val3","val4"],
        ["val1","val2","val3","val4"]
      ]
    }},
    {{
      "slide_num": 8,
      "type": "conclusion",
      "title": "Key Takeaways",
      "bullets": ["Main finding 1","Main finding 2","Important formula learned","Practical application","Further study direction"]
    }}
  ]
}}

Generate exactly {num_slides} slides.
Prioritize: lecture and formula slides for technical content, bullets for explanations, tables for data, stat_callout for key numbers.
Every formula slide MUST have a worked example with step-by-step calculation.
Be as detailed and specific as the document allows."""

        raw_text = call_gemini(api_key, pdf_b64, prompt)

        show_progress("🔍 Parsing content…", 45)
        clean = raw_text.strip()
        clean = re.sub(r"^```(?:json)?", "", clean).strip()
        clean = re.sub(r"```$",          "", clean).strip()
        start = clean.find("{")
        end   = clean.rfind("}") + 1
        if start == -1 or end == 0:
            raise ValueError("No JSON in Gemini response.")
        plan = json.loads(clean[start:end])

        show_progress("✅ Content ready — designing slides…", 55)

        # Preview
        prev = ""
        for s in plan.get("slides",[])[:8]:
            bl = ""
            t  = s.get("type","")
            if s.get("bullets"):
                bl = "".join(f"· {b[:70]}<br>" for b in s["bullets"][:3])
            elif s.get("formula"):
                bl = f"📐 {s['formula'][:80]}"
            elif s.get("theory"):
                bl = s["theory"][:100]
            elif s.get("stats"):
                bl = " | ".join(f"<b>{x['value']}</b>" for x in s["stats"][:3])
            elif s.get("headers"):
                bl = " · ".join(s["headers"][:4])
            prev += (
                f'<div class="slide-preview">'
                f'<div class="slide-num">Slide {s.get("slide_num","")} '
                f'<span class="slide-type-badge">{t.upper()}</span></div>'
                f'<div class="slide-title-prev">{s.get("title","")}</div>'
                f'<div class="slide-bullets">{bl}</div>'
                f'</div>'
            )
        preview_box.markdown(prev, unsafe_allow_html=True)

        show_progress("🎨 Building slides with python-pptx…", 68)

        prs = new_prs()
        total = len(plan.get("slides",[]))
        for i, s in enumerate(plan.get("slides",[])):
            pct = 68 + int((i / max(total,1)) * 25)
            show_progress(f"🖼️ Building slide {i+1} of {total}…", pct)
            build_slide(prs, s, theme)

        show_progress("💾 Saving presentation…", 94)
        buf = io.BytesIO()
        prs.save(buf)
        buf.seek(0)
        pptx_bytes = buf.read()

        show_progress("✅ Done!", 100)
        status_el.empty()
        prog_el.empty()

        n = len(plan.get("slides",[]))
        st.markdown(
            f'<div class="success-box">'
            f'<div style="font-size:3rem">🎓</div>'
            f'<div class="success-title">Academic Presentation Ready!</div>'
            f'<div class="success-sub">{n} slides · {selected_theme} · {len(pptx_bytes)//1024} KB</div>'
            f'</div>',
            unsafe_allow_html=True
        )

        safe = re.sub(r"[^a-zA-Z0-9_\- ]","",
                      plan.get("title","presentation"))[:40].strip().replace(" ","_")
        st.download_button(
            "⬇️  Download PowerPoint (.pptx)",
            data=pptx_bytes,
            file_name=f"{safe}.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True,
        )

        with st.expander("📋 View full slide outline"):
            for s in plan.get("slides",[]):
                t = s.get("type","")
                st.markdown(f"**Slide {s.get('slide_num')} — {s.get('title')}** `{t}`")
                if s.get("formula"): st.code(s["formula"], language=None)
                if s.get("calculation"): st.code(s["calculation"], language=None)
                for b in s.get("bullets",[]): st.markdown(f"  - {b}")
                for x in s.get("stats",[]): st.markdown(f"  - **{x['value']}** — {x['label']}")
                if s.get("headers"):
                    st.markdown("  *Table: " + " | ".join(s["headers"]) + "*")
                st.markdown("---")

    except json.JSONDecodeError as e:
        st.error(f"Could not parse AI response as JSON: {e}")
        with st.expander("Raw Gemini response"):
            st.code(raw_text[:3000] if raw_text else "No response captured")
    except ValueError as e:
        st.error(str(e))
    except Exception as e:
        st.error(f"Unexpected error: {e}")
        import traceback
        st.code(traceback.format_exc())
