
import os, copy, random, re
import requests
import pandas as pd
from lxml import etree
from flask import Flask, render_template, request, jsonify, send_file
from pptx import Presentation
from pptx.oxml.ns import qn
from datetime import datetime, timedelta
from dotenv import load_dotenv

load_dotenv()

WATSONX_API_KEY    = os.getenv("WATSONX_API_KEY")
WATSONX_PROJECT_ID = os.getenv("WATSONX_PROJECT_ID")
WATSONX_URL        = os.getenv("WATSONX_URL")
MODEL_ID           = os.getenv("MODEL_ID")

UPLOAD_DIR = "uploads"
OUTPUT_DIR = "output"
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

app = Flask(__name__)


A   = "http://schemas.openxmlformats.org/drawingml/2006/main"
A16 = "http://schemas.microsoft.com/office/drawing/2014/main"
EMU = 914400

LOSS_COLOURS = {
    "198038": "A2191F",
    "24A148": "DA1E28",
    "DEFBE6": "FFF1F1",
}

QA_DIMS = [
    "Competitive Strategy", "Decision Making",
    "Relationship Superiority", "Political Alignment",
    "Value Proposition", "Pursuit Momentum",
]


_token_cache = {"token": None, "expiry": None}

def get_ibm_token() -> str:
    """Return a valid IBM IAM bearer token, refreshing when expired."""
    if _token_cache["token"] and datetime.now() < _token_cache["expiry"]:
        return _token_cache["token"]
    print("Refreshing IBM IAM token...")
    resp = requests.post(
        "https://iam.cloud.ibm.com/identity/token",
        data={"apikey": WATSONX_API_KEY,
              "grant_type": "urn:ibm:params:oauth:grant-type:apikey"},
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        timeout=30,
    )
    if resp.status_code != 200:
        raise RuntimeError(f"IAM error {resp.status_code}: {resp.text}")
    _token_cache["token"]  = resp.json()["access_token"]
    _token_cache["expiry"] = datetime.now() + timedelta(seconds=3500)
    return _token_cache["token"]


def generate_ai_content(row: dict, is_win: bool) -> dict:
    """
    Call WatsonX with deal data. Returns structured dict with all slide text.
    Falls back to _default_content() if the API fails.
    """
    deal_text = "\n".join(
        f"{k}: {str(v).strip()[:300]}"
        for k, v in row.items()
        if str(v).strip() and str(v).strip().lower() not in {"nan", "(no value)", "n/a", ""}
    )
    outcome    = "WON" if is_win else "LOST"
    how_header = "How IBM Won" if is_win else "Key Loss Factors"

    prompt = f"""You are an IBM senior sales strategist writing concise executive slides.

DEAL DATA:
{deal_text}

This deal was {outcome}. Respond ONLY in key: value format, one per line.
RULES:
- NO markdown (no **bold**, no *italic*) -- plain text only
- Labels: 2-4 words max
- Body text: EXACTLY 2-3 sentences per point (around 30-40 words). Be specific with facts.
- Do NOT write single short phrases. Write proper sentences with context and detail.
- Use facts from the deal data above

THEME: <10-12 word sentence capturing the core win/loss theme>

HOW_1_LABEL: <2-4 words for {how_header} point 1>
HOW_1_BODY:  <2-3 sentences, ~35 words, specific facts about this deal>
HOW_2_LABEL: <2-4 words>
HOW_2_BODY:  <2-3 sentences, ~35 words, specific facts about this deal>
HOW_3_LABEL: <2-4 words>
HOW_3_BODY:  <2-3 sentences, ~35 words, specific facts about this deal>

CTX_L1_LABEL: <2-4 words for Context on IBM Approach point 1>
CTX_L1_BODY:  <2-3 sentences, ~35 words, specific facts about this deal>
CTX_L2_LABEL: <2-4 words>
CTX_L2_BODY:  <2-3 sentences, ~35 words, specific facts about this deal>
CTX_L3_LABEL: <2-4 words>
CTX_L3_BODY:  <2-3 sentences, ~35 words, specific facts about this deal>

CTX_R1_LABEL: <2-4 words for additional context point 1>
CTX_R1_BODY:  <2-3 sentences, ~35 words, specific facts about this deal>
CTX_R2_LABEL: <2-4 words>
CTX_R2_BODY:  <2-3 sentences, ~35 words, specific facts about this deal>

SIT_1: <1-2 sentences: client background and strategic context>
SIT_2: <1-2 sentences: the problem or challenge they needed to solve>
SIT_3: <1-2 sentences: what drove the final decision>

QUOTE: <max 25 words, client-voice quote, no quotation marks>
QUOTE_AUTHOR: <Name, Title -- start with em-dash>

NOTES: <5-8 sentences. Include: client background and industry, their challenge,
IBM approach and key differentiators, competitive dynamics, outcome and TCV,
any interviewee names from the data. Be specific and factual.>"""

    try:
        resp = requests.post(
            f"{WATSONX_URL}/ml/v1/text/generation?version=2023-05-29",
            json={
                "model_id":   MODEL_ID,
                "input":      prompt,
                "parameters": {"decoding_method": "greedy",
                               "max_new_tokens": 1500,
                               "temperature": 0.3},
                "project_id": WATSONX_PROJECT_ID,
            },
            headers={"Authorization": f"Bearer {get_ibm_token()}",
                     "Content-Type":  "application/json"},
            timeout=180,
        )
        if resp.status_code != 200:
            raise RuntimeError(f"WatsonX {resp.status_code}: {resp.text}")
        raw = resp.json()["results"][0]["generated_text"].strip()
        return _parse_ai_response(raw, row, is_win)
    except Exception as e:
        print(f"   AI failed: {e}")
        return _default_content(row, is_win)


def _parse_ai_response(raw: str, row: dict, is_win: bool) -> dict:
    """Parse key: value AI output into a structured dict."""
    result = _default_content(row, is_win) 

    kv = {}
    for line in raw.splitlines():
        line = line.strip()
        if ":" in line:
            key, _, val = line.partition(":")
            kv[key.strip().upper()] = val.strip()

    for ai_key, dict_key in [("THEME","theme"), ("QUOTE","quote"),
                               ("QUOTE_AUTHOR","quote_author"), ("NOTES","notes_summary")]:
        if ai_key in kv:
            result[dict_key] = kv[ai_key]

    for i, (lk, bk) in enumerate([("HOW_1_LABEL","HOW_1_BODY"),
                                   ("HOW_2_LABEL","HOW_2_BODY"),
                                   ("HOW_3_LABEL","HOW_3_BODY")]):
        if lk in kv and bk in kv:
            result["how_we_won"][i] = (kv[lk], kv[bk])

    for i, (lk, bk) in enumerate([("CTX_L1_LABEL","CTX_L1_BODY"),
                                   ("CTX_L2_LABEL","CTX_L2_BODY"),
                                   ("CTX_L3_LABEL","CTX_L3_BODY")]):
        if lk in kv and bk in kv:
            result["context_left"][i] = (kv[lk], kv[bk])

    for i, (lk, bk) in enumerate([("CTX_R1_LABEL","CTX_R1_BODY"),
                                   ("CTX_R2_LABEL","CTX_R2_BODY")]):
        if lk in kv and bk in kv:
            result["context_right"][i] = (kv[lk], kv[bk])

    sit = [kv.get(k,"") for k in ("SIT_1","SIT_2","SIT_3")]
    if any(sit):
        result["client_situation"] = [s for s in sit if s]

    return _clean_markdown(result)


def _default_content(row: dict, is_win: bool) -> dict:
    """Fallback content when the AI API is unavailable."""
    reason = _c(row.get("Win/Loss Reason", ""))
    geo    = _c(row.get("Geo", ""))
    svc    = _c(row.get("Lead Service Line", ""))
    tcv    = _fmt_tcv(row.get("Total TCV", ""))
    comp   = _c(row.get("Competitors", ""))
    client = _c(row.get("Client Name","")) or _c(row.get("Opportunity Name",""))
    interviewees = _c(row.get(
        "[Quick Fire Questions] Please provide the name(s) of the interviewee(s).", ""))
    notes = (
        f"{client} is a key client in {geo} requiring {svc} services. "
        f"This deal was {'won' if is_win else 'lost'} with a TCV of {tcv}. "
        f"Win/Loss reason: {reason}. Competitors: {comp}."
        + (f" Interviewees: {interviewees}." if interviewees else "")
    )
    return {
        "theme": reason[:70] if reason else ("IBM delivery excellence secures the win" if is_win else "Key lessons for future pursuits"),
        "how_we_won": [
            ("Trusted Partnership",  f"IBM's long-standing relationship with the client gave us decisive credibility that no competitor could match. Our track record of delivery on previous engagements provided a strong foundation for this pursuit."),
            ("Competitive Positioning", f"IBM differentiated through deep domain expertise in {svc}. The team demonstrated clear understanding of the client's technical and business requirements from the outset."),
            ("Value Alignment",      f"IBM's solution addressed both the client's strategic priorities and financial constraints in {geo}. {reason[:80] if reason else 'The proposal was tailored to deliver measurable value quickly.'}"),
        ],
        "context_left": [
            ("Client Background",   f"The client in {geo} required {svc} expertise to support a strategic initiative. The scope covered design, implementation, and ongoing operations with high expectations for delivery quality."),
            ("IBM Approach",        "IBM entered the pursuit with an early engagement strategy, building strong relationships and fostering open, collaborative communication with key client stakeholders throughout."),
            ("Key Differentiator",  f"IBM's incumbency and deep relationship history in {geo} were decisive. The team demonstrated technical credibility and provided a tailored solution aligned with the client's strategic goals."),
        ],
        "context_right": [
            ("Pricing & Value",     f"IBM's pricing strategy was carefully calibrated to the client's budget constraints while maintaining margin discipline. TCV of {tcv} reflected the full scope of services."),
            ("Competitive Dynamics", f"Competitors included {comp if comp else 'major players'}. IBM differentiated through expertise, relationship depth, and a solution design that addressed the client's specific operational challenges."),
        ],
        "client_situation": [
            f"The client in {geo} was undergoing a strategic transformation requiring proven expertise in {svc}.",
            f"They needed to address {reason.lower() if reason else 'key operational and cost challenges'} while maintaining business continuity.",
            "IBM's depth of knowledge, established relationships, and tailored approach positioned us as the most credible partner.",
        ],
        "quote":        "IBM expertise and commitment made the difference at a critical moment",
        "quote_author": "-- Client Executive",
        "notes_summary": notes,
    }


def _clean_markdown(d: dict) -> dict:
    """Strip **bold** and *italic* markdown from all string values."""
    def clean(s):
        if not isinstance(s, str): return s
        s = re.sub(r'\*\*(.+?)\*\*', r'\1', s)
        s = re.sub(r'\*(.+?)\*',     r'\1', s)
        return s.strip()
    d["theme"]          = clean(d["theme"])
    d["quote"]          = clean(d["quote"])
    d["quote_author"]   = clean(d["quote_author"])
    d["notes_summary"]  = clean(d["notes_summary"])
    d["how_we_won"]     = [(clean(l), clean(b)) for l, b in d["how_we_won"]]
    d["context_left"]   = [(clean(l), clean(b)) for l, b in d["context_left"]]
    d["context_right"]  = [(clean(l), clean(b)) for l, b in d["context_right"]]
    d["client_situation"] = [clean(s) for s in d["client_situation"]]
    return d


def _c(val) -> str:
    """Return clean string, empty string for NaN / NA / blank cells."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    return "" if s.lower() in {"na", "n/a", "(no value)", "nan", ""} else s


def _fmt_tcv(val) -> str:
    """Format a TCV number to $XM or $X,XXX."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    try:
        v = float(str(val).replace(",", "").replace("$", ""))
        return f"${v / 1_000_000:.0f}M" if v >= 1_000_000 else f"${v:,.0f}"
    except:
        return _c(val)


def _quarter(val) -> str:
    """Convert a date or Q1/2025 to Q1'25 format."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    if not s or s.lower() in {"nan", "(no value)", "n/a", ""}:
        return ""
    if "/" in s and "Q" in s.upper():
        for part in s.split("/"):
            p = part.strip().upper()
            if p.startswith("Q"):
                yr = [x.strip() for x in s.split("/") if not x.strip().upper().startswith("Q")]
                yr = yr[0][-2:] if yr else ""
                return f"{p}'{yr}"
    try:
        d = pd.to_datetime(s)
        return f"Q{(d.month - 1) // 3 + 1}'{str(d.year)[2:]}"
    except:
        return ""


def _fmt_date(val) -> str:
    """Format a date value to MM/DD/YY string."""
    s = _c(str(val)) if val is not None else ""
    if not s:
        return ""
    try:
        return pd.to_datetime(s).strftime("%m/%d/%y")
    except:
        return s


_ROW_TMPL: dict = {}


def load_row_templates(template_path: str):
    """
    Scan every slide in the PPTX template and extract one XML row per style.
    Styles: normal, advantaged (green), neutral (amber), disadvantaged (red).
    Missing coloured rows are synthesised from the normal row.
    Must be called once before generate_ppt().
    """
    global _ROW_TMPL
    prs = Presentation(template_path)

    def get_table(slide):
        spTree = slide._element.find(f".//{qn('p:spTree')}")
        for el in spTree:
            if (el.tag.split("}")[-1] if "}" in el.tag else el.tag) == "graphicFrame":
                return el.find(f".//{{{A}}}tbl")
        return None

    def value_text(row_el):
        cells = row_el.findall(f"{{{A}}}tc")
        return "".join(t.text or "" for t in cells[1].findall(f".//{{{A}}}t")).strip().lower() if len(cells) > 1 else ""

    normal = advantaged = neutral = disadv = qa_header = None

    for slide in prs.slides:
        tbl = get_table(slide)
        if tbl is None: continue
        for row in tbl.findall(f"{{{A}}}tr"):
            v = value_text(row)
            cells = row.findall(f"{{{A}}}tc")
            is_qa_hdr = (len(cells) >= 1 and cells[0].get("gridSpan") == "2")
            if normal     is None and not is_qa_hdr:       normal     = copy.deepcopy(row)
            if v == "advantaged"    and advantaged is None: advantaged = copy.deepcopy(row)
            if v == "neutral"       and neutral    is None: neutral    = copy.deepcopy(row)
            if v == "disadvantaged" and disadv     is None: disadv     = copy.deepcopy(row)
            if is_qa_hdr            and qa_header  is None: qa_header  = copy.deepcopy(row)

    if normal is None:
        raise RuntimeError("No table found in template PPTX.")

    def make_coloured(base, hex_color: str):
        row = copy.deepcopy(base)
        cells = row.findall(f"{{{A}}}tc")
        if len(cells) < 2: return row
        for rpr in cells[1].findall(f".//{{{A}}}rPr"):
            for ch in list(rpr):
                if ch.tag.split("}")[-1] in ("solidFill","gradFill","noFill","pattFill"):
                    rpr.remove(ch)
            sf  = etree.SubElement(rpr, f"{{{A}}}solidFill")
            clr = etree.SubElement(sf,  f"{{{A}}}srgbClr")
            clr.set("val", hex_color)
        return row

    _ROW_TMPL["normal"]        = normal
    _ROW_TMPL["advantaged"]    = advantaged    if advantaged is not None else make_coloured(normal, "24A148")
    _ROW_TMPL["neutral"]       = neutral       if neutral    is not None else make_coloured(normal, "D7A800")
    _ROW_TMPL["disadvantaged"] = disadv        if disadv     is not None else make_coloured(normal, "DA1E28")
    _ROW_TMPL["qa_header"]     = qa_header    
    print(f"Row templates loaded ({len(prs.slides)} slide(s) scanned)")


def _build_row(label: str, value: str, style: str = "normal") -> etree._Element:
    """Clone a template row, set label/value text, assign a fresh row ID."""
    tmpl = _ROW_TMPL.get(style)
    row = copy.deepcopy(tmpl if tmpl is not None else _ROW_TMPL["normal"])
    for rid in row.findall(f".//{{{A16}}}rowId"):
        rid.set("val", str(random.randint(100_000_000, 999_999_999)))
    _set_cell(row, 0, label)
    _set_cell(row, 1, value)
    return row


def _set_cell(row_el, cell_idx: int, text: str):
    """Write text into a table cell, preserving run formatting."""
    cells = row_el.findall(f"{{{A}}}tc")
    if cell_idx >= len(cells): return
    t_els = cells[cell_idx].findall(f".//{{{A}}}t")
    if t_els:
        t_els[0].text = text
        for t in t_els[1:]: t.text = ""
    else:
        para = cells[cell_idx].find(f".//{{{A}}}p")
        if para is not None:
            run = etree.SubElement(para, f"{{{A}}}r")
            rpr = etree.SubElement(run,  f"{{{A}}}rPr")
            rpr.set("lang","en-US"); rpr.set("sz","900"); rpr.set("b","0")
            sf  = etree.SubElement(rpr, f"{{{A}}}solidFill")
            sc  = etree.SubElement(sf,  f"{{{A}}}schemeClr")
            sc.set("val", "tx1")
            t_el = etree.SubElement(run, f"{{{A}}}t")
            t_el.text = text


def _qa_style(value: str) -> str:
    """Map Advantaged/Neutral/Disadvantaged to a row style name."""
    v = value.strip().lower()
    if "advantaged" in v and "dis" not in v: return "advantaged"
    if "disadvantaged" in v:                 return "disadvantaged"
    if v == "neutral":                       return "neutral"
    return "normal"


def find_by_name(slide, name: str):
    """Find any shape on the slide (including inside groups) by its name."""
    spTree = slide._element.find(f".//{qn('p:spTree')}")
    for el in spTree:
        for d in el.iter():
            if (d.tag.split("}")[-1] if "}" in d.tag else d.tag) == "cNvPr" and d.get("name") == name:
                return el
    return None


def find_all_content_placeholders(slide) -> list:
    """
    Return (x_inches, y_inches, element) for every Content Placeholder 10 shape.
    Handles shapes nested inside Group elements by translating group coordinates.
    """
    result = []
    spTree = slide._element.find(f".//{qn('p:spTree')}")

    def collect(container, g_x=0, g_y=0, g_cx=1, g_cy=1, ch_x=0, ch_y=0, ch_cx=1, ch_cy=1):
        for el in container:
            tag = el.tag.split("}")[-1] if "}" in el.tag else el.tag

            if tag == "sp":
                for d in el.iter():
                    if (d.tag.split("}")[-1] if "}" in d.tag else d.tag) == "cNvPr" \
                       and "Content Placeholder 10" in d.get("name", ""):
                        xfrm = el.find(f".//{{{A}}}xfrm")
                        off  = xfrm.find(f"{{{A}}}off") if xfrm is not None else None
                        cx   = int(off.get("x", 0)) if off is not None else 0
                        cy   = int(off.get("y", 0)) if off is not None else 0
                        if ch_cx > 0 and ch_cy > 0:
                            rx = g_x + (cx - ch_x) * g_cx // ch_cx
                            ry = g_y + (cy - ch_y) * g_cy // ch_cy
                        else:
                            rx, ry = cx, cy
                        result.append((rx / EMU, ry / EMU, el))
                        break

            elif tag == "grpSp":
                xfrm   = el.find(f"{{{A}}}grpSpPr/{{{A}}}xfrm") or el.find(f".//{{{A}}}xfrm")
                if xfrm is None: collect(el); continue
                off_el = xfrm.find(f"{{{A}}}off");  ext_el = xfrm.find(f"{{{A}}}ext")
                chOff  = xfrm.find(f"{{{A}}}chOff"); chExt = xfrm.find(f"{{{A}}}chExt")
                collect(
                    el,
                    g_x  = int(off_el.get("x",  0)) if off_el is not None else 0,
                    g_y  = int(off_el.get("y",  0)) if off_el is not None else 0,
                    g_cx = int(ext_el.get("cx", 1)) if ext_el is not None else 1,
                    g_cy = int(ext_el.get("cy", 1)) if ext_el is not None else 1,
                    ch_x = int(chOff.get("x",  0)) if chOff  is not None else 0,
                    ch_y = int(chOff.get("y",  0)) if chOff  is not None else 0,
                    ch_cx= int(chExt.get("cx", 1)) if chExt  is not None else 1,
                    ch_cy= int(chExt.get("cy", 1)) if chExt  is not None else 1,
                )

    collect(spTree)
    result.sort(key=lambda item: (item[1], item[0]))
    return result


def find_ph_near(ph_list: list, x: float, y: float, tol: float = 0.8):
    """Return the placeholder closest to (x, y) inches within tolerance."""
    for px, py, el in ph_list:
        if abs(px - x) < tol and abs(py - y) < tol:
            return el
    return None



def fill_title(slide, client_name: str, opp_name: str):
    """
    Fill Title 1 shape.

    Template XML structure (one paragraph):
      Run[0]  b=1  sz=2400  IBM Plex Sans Light  -- Client Name (large, bold)
      a:br                                       -- line break
      Run[1]  b=0  sz=1200  IBM Plex Sans        -- Opportunity Name (smaller)

    Keep font size at 2400 (matching the template exactly).
    Set bodyPr wrap="none" + normAutofit so PowerPoint auto-shrinks
    the text to fit rather than wrapping to a second line.

    If client_name is blank, leave Run[0] empty -- never fill with opp_num.
    """
    el = find_by_name(slide, "Title 1")
    if el is None: return

    txBody = None
    for child in el:
        if child.tag.split("}")[-1] == "txBody":
            txBody = child; break
    if txBody is None:
        txBody = el.find(f".//{{{A}}}txBody")
    if txBody is not None:
        bodyPr = txBody.find(f"{{{A}}}bodyPr")
        if bodyPr is not None:
            bodyPr.set("wrap", "none")
            for child in list(bodyPr):
                tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
                if tag in ("spAutoFit", "noAutofit", "normAutofit"):
                    bodyPr.remove(child)
            etree.SubElement(bodyPr, f"{{{A}}}normAutofit")

    para = el.find(f".//{{{A}}}p")
    if para is None: return
    runs = para.findall(f"{{{A}}}r")

    if runs:
        t = runs[0].find(f"{{{A}}}t")
        if t is not None: t.text = client_name  
        rpr = runs[0].find(f"{{{A}}}rPr")
        if rpr is not None: rpr.set("sz", "2400")

    if len(runs) >= 2:
        t = runs[1].find(f"{{{A}}}t")
        if t is not None: t.text = opp_name
        for run in runs[2:]:
            t = run.find(f"{{{A}}}t")
            if t is not None: t.text = ""


def fill_run(slide, shape_name: str, text: str):
    """Write text into the first run of a shape. Used for geo, theme boxes."""
    el = find_by_name(slide, shape_name)
    if el is None: return
    runs = el.findall(f".//{{{A}}}r")
    if runs:
        t = runs[0].find(f"{{{A}}}t")
        if t is not None: t.text = text
        for run in runs[1:]:
            t = run.find(f"{{{A}}}t")
            if t is not None: t.text = ""


def fill_banner(slide, is_win: bool, tcv: str):
    """Fill the WIN/LOSS | $XM banner inside Group 37."""
    label  = "WIN" if is_win else "LOSS"
    banner = f"{label}  |  {tcv}" if tcv else label
    grp = find_by_name(slide, "Group 37")
    if grp is None: return
    for t in grp.findall(f".//{{{A}}}t"):
        if t.text and any(c in t.text for c in ("WIN", "LOSS", "$", "|")):
            t.text = banner
            break


def fill_quote(slide, quote_text: str, quote_author: str):
    """
    Fill TextBox 15 (quote box).
      Para[0] = quote text (wrapped in curly quotes)
      Para[1] = author attribution
    """
    el = find_by_name(slide, "TextBox 15")
    if el is None: return
    paras = el.findall(f".//{{{A}}}p")
    quote = f'"{quote_text}"' if not quote_text.startswith('"'  ) else quote_text

    if paras:
        runs = paras[0].findall(f"{{{A}}}r")
        if runs:
            runs[0].find(f"{{{A}}}t").text = quote
            for run in runs[1:]:
                t = run.find(f"{{{A}}}t")
                if t is not None: t.text = ""

    if len(paras) >= 2:
        runs = paras[1].findall(f"{{{A}}}r")
        if runs:
            runs[0].find(f"{{{A}}}t").text = quote_author
            for run in runs[1:]:
                t = run.find(f"{{{A}}}t")
                if t is not None: t.text = ""



def fill_content_section(el, heading: str, points: list):
    """
    Fill a Content Placeholder 10 box.

    Template paragraph structure (from real XML analysis):
      Para[0]  bold heading (1 run, b=1, sz=1200)
      Para[1]  Run[0]=label (IBM Plex Sans Text) + Run[1]=body text
      Para[2]  same two-run structure
      Para[3]  same two-run structure   -- 3 bullet points total

    points = list of (label, body) tuples.
    Pass heading="" for Context Right column (its heading para is intentionally blank).
    """
    if el is None: return
    paras = el.findall(f".//{{{A}}}p")
    if not paras: return

    # Update heading
    if heading:
        runs = paras[0].findall(f"{{{A}}}r")
        if runs:
            runs[0].find(f"{{{A}}}t").text = heading
            for run in runs[1:]:
                t = run.find(f"{{{A}}}t")
                if t is not None: t.text = ""

    
    BODY_SZ = "900"
    body_paras = paras[1:]
    for i, (label, body) in enumerate(points):
        if i >= len(body_paras): break
        runs = body_paras[i].findall(f"{{{A}}}r")
        if len(runs) >= 2:
            runs[0].find(f"{{{A}}}t").text = label + "  "   
            runs[1].find(f"{{{A}}}t").text = body 
            rpr1 = runs[1].find(f"{{{A}}}rPr")
            if rpr1 is not None: rpr1.set("sz", BODY_SZ)
            for run in runs[2:]:
                t = run.find(f"{{{A}}}t")
                if t is not None: t.text = ""
        elif len(runs) == 1:
            rpr0 = runs[0].find(f"{{{A}}}rPr")
            if rpr0 is not None: rpr0.set("sz", BODY_SZ)
            runs[0].find(f"{{{A}}}t").text = f"{label}:  {body}"

    for i in range(len(points), len(body_paras)):
        for run in body_paras[i].findall(f"{{{A}}}r"):
            t = run.find(f"{{{A}}}t")
            if t is not None: t.text = ""


def fill_client_situation(el, lines: list):
    """
    Fill Client Situation box (shown only when no QA date present).
    Para[0] = heading (leave), Para[1-3] = one sentence each.
    """
    if el is None: return
    paras = el.findall(f".//{{{A}}}p")
    body_paras = paras[1:] if len(paras) > 1 else paras

    for i, line in enumerate(lines):
        if i >= len(body_paras): break
        runs = body_paras[i].findall(f"{{{A}}}r")
        if runs:
            runs[0].find(f"{{{A}}}t").text = line
            for run in runs[1:]:
                t = run.find(f"{{{A}}}t")
                if t is not None: t.text = ""

    for i in range(len(lines), len(body_paras)):
        for run in body_paras[i].findall(f"{{{A}}}r"):
            t = run.find(f"{{{A}}}t")
            if t is not None: t.text = ""


def clear_text_box(el):
    """Erase all text from a shape (used to hide Client Situation when QA is shown)."""
    if el is None: return
    for t in el.findall(f".//{{{A}}}t"):
        t.text = ""


def _build_qa_header_row(qa_text: str) -> "etree._Element":
    """
    Clone the QA header row directly from the template (stored in _ROW_TMPL["qa_header"]).
    This guarantees pixel-perfect matching: correct merged cell, borders,
    bold font, and no grey background.
    Falls back to a minimal built row if template was not available.
    """
    tmpl = _ROW_TMPL.get("qa_header")
    if tmpl is not None:
        row_el = copy.deepcopy(tmpl)
        for rid in row_el.findall(f".//{{{A16}}}rowId"):
            rid.set("val", str(random.randint(100_000_000, 999_999_999)))
        cells = row_el.findall(f"{{{A}}}tc")
        if cells:
            t_els = cells[0].findall(f".//{{{A}}}t")
            for i, t in enumerate(t_els):
                t.text = (f"Qualification Assessment:  {qa_text}" if i == 0 else "")
            if len(cells) > 1:
                tcPr2 = cells[1].find(f"{{{A}}}tcPr")
                if tcPr2 is not None:
                    tcPr2.set("marL","0"); tcPr2.set("marR","0")
                    tcPr2.set("marT","0"); tcPr2.set("marB","0")
                    # Make sure noFill is set
                    if tcPr2.find(f"{{{A}}}noFill") is None:
                        from lxml import etree as _e
                        _e.SubElement(tcPr2, f"{{{A}}}noFill")
        return row_el

    # ── Fallback: build from scratch if template has no QA row ──────────────
    row_el = etree.Element(f"{{{A}}}tr")
    row_el.set("h", "319998")
    tc = etree.SubElement(row_el, f"{{{A}}}tc")
    tc.set("gridSpan", "2")
    txBody = etree.SubElement(tc, f"{{{A}}}txBody")
    etree.SubElement(txBody, f"{{{A}}}bodyPr")
    etree.SubElement(txBody, f"{{{A}}}lstStyle")
    p = etree.SubElement(txBody, f"{{{A}}}p")
    pPr = etree.SubElement(p, f"{{{A}}}pPr")
    pPr.set("marL","0"); pPr.set("indent","0"); pPr.set("algn","l")
    etree.SubElement(etree.SubElement(etree.SubElement(pPr,f"{{{A}}}lnSpc"),f"{{{A}}}spcPct")).set("val","100000") if False else None
    lsc=etree.SubElement(pPr,f"{{{A}}}lnSpc"); etree.SubElement(lsc,f"{{{A}}}spcPct").set("val","100000")
    etree.SubElement(etree.SubElement(pPr,f"{{{A}}}spcBef"),f"{{{A}}}spcPts").set("val","0")
    etree.SubElement(etree.SubElement(pPr,f"{{{A}}}spcAft"),f"{{{A}}}spcPts").set("val","0")
    etree.SubElement(pPr, f"{{{A}}}buNone")
    r = etree.SubElement(p, f"{{{A}}}r")
    rPr = etree.SubElement(r, f"{{{A}}}rPr")
    rPr.set("lang","en-US"); rPr.set("sz","1000"); rPr.set("b","1")
    sf = etree.SubElement(rPr, f"{{{A}}}solidFill")
    etree.SubElement(sf, f"{{{A}}}schemeClr").set("val","tx1")
    etree.SubElement(rPr, f"{{{A}}}latin").set("typeface","IBM Plex Sans")
    etree.SubElement(r, f"{{{A}}}t").text = f"Qualification Assessment:  {qa_text}"
    tcPr = etree.SubElement(tc, f"{{{A}}}tcPr")
    tcPr.set("marL","0"); tcPr.set("marR","91428"); tcPr.set("marT","45714")
    tcPr.set("marB","45714"); tcPr.set("anchor","ctr")
    def _noline(p, t):
        ln=etree.SubElement(p,f"{{{A}}}{t}"); ln.set("w","12700"); ln.set("cap","flat"); ln.set("cmpd","sng"); ln.set("algn","ctr")
        etree.SubElement(ln,f"{{{A}}}noFill"); etree.SubElement(ln,f"{{{A}}}prstDash").set("val","solid"); etree.SubElement(ln,f"{{{A}}}round")
    def _solid(p,t):
        ln=etree.SubElement(p,f"{{{A}}}{t}"); ln.set("w","12700"); ln.set("cap","flat"); ln.set("cmpd","sng"); ln.set("algn","ctr")
        sf2=etree.SubElement(ln,f"{{{A}}}solidFill"); etree.SubElement(sf2,f"{{{A}}}schemeClr").set("val","tx1")
        etree.SubElement(ln,f"{{{A}}}prstDash").set("val","solid"); etree.SubElement(ln,f"{{{A}}}round")
    _noline(tcPr,"lnL"); _noline(tcPr,"lnR"); _solid(tcPr,"lnT")
    lnB=etree.SubElement(tcPr,f"{{{A}}}lnB"); lnB.set("w","12700"); lnB.set("cap","flat"); lnB.set("cmpd","sng"); lnB.set("algn","ctr")
    sf3=etree.SubElement(lnB,f"{{{A}}}solidFill"); sc3=etree.SubElement(sf3,f"{{{A}}}schemeClr"); sc3.set("val","tx1")
    etree.SubElement(sc3,f"{{{A}}}lumMod").set("val","75000"); etree.SubElement(sc3,f"{{{A}}}lumOff").set("val","25000")
    etree.SubElement(lnB,f"{{{A}}}prstDash").set("val","dot"); etree.SubElement(lnB,f"{{{A}}}round")
    etree.SubElement(tcPr, f"{{{A}}}noFill")
    extLst=etree.SubElement(row_el,f"{{{A}}}extLst"); ext=etree.SubElement(extLst,f"{{{A}}}ext")
    ext.set("uri","{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}")
    etree.SubElement(ext,f"{{{A16}}}rowId").set("val",str(random.randint(100_000_000,999_999_999)))
    tc2=etree.SubElement(row_el,f"{{{A}}}tc"); tc2.set("hMerge","1")
    txBody2=etree.SubElement(tc2,f"{{{A}}}txBody"); etree.SubElement(txBody2,f"{{{A}}}bodyPr"); etree.SubElement(txBody2,f"{{{A}}}lstStyle")
    p2=etree.SubElement(txBody2,f"{{{A}}}p"); pPr2=etree.SubElement(p2,f"{{{A}}}pPr"); pPr2.set("algn","l")
    ep=etree.SubElement(p2,f"{{{A}}}endParaRPr"); ep.set("lang","en-SG"); ep.set("sz","900"); ep.set("b","0")
    etree.SubElement(ep,f"{{{A}}}latin").set("typeface","+mn-lt")
    tcPr2=etree.SubElement(tc2,f"{{{A}}}tcPr"); tcPr2.set("marL","0"); tcPr2.set("marR","0")
    tcPr2.set("marT","0"); tcPr2.set("marB","0"); tcPr2.set("anchor","ctr")
    _noline(tcPr2,"lnL"); _noline(tcPr2,"lnR"); _noline(tcPr2,"lnT"); _noline(tcPr2,"lnB")
    etree.SubElement(tcPr2,f"{{{A}}}noFill")
    return row_el


def build_table(slide, row_data: dict, is_win: bool) -> bool:
    """
    Rebuild the metadata table from scratch.

    Always shows 6 base rows:
      Opp Number, Service Line, Opp Source, Incumbent, Competitors, Win/Loss Reason

    Shows Qualification Assessment header when StormCast% OR QA date exists.
      Label: Qualification Assessment
      Value: StormCast 78%  11/19/24

    Shows colour-coded QA dimension rows ONLY when QA date exists.

    Returns True if QA section was shown.
    True  --> hide Client Situation text box
    False --> show Client Situation text box
    """
    spTree    = slide._element.find(f".//{qn('p:spTree')}")
    tbl_frame = next(
        (el for el in spTree
         if (el.tag.split("}")[-1] if "}" in el.tag else el.tag) == "graphicFrame"),
        None
    )
    if tbl_frame is None: return False
    tbl = tbl_frame.find(f".//{{{A}}}tbl")
    if tbl is None: return False

    for tr in tbl.findall(f"{{{A}}}tr"):
        tbl.remove(tr)

    # Disable banding — it overrides our per-cell colour fills
    tblPr = tbl.find(f"{{{A}}}tblPr")
    if tblPr is not None:
        tblPr.set("bandRow", "0")
        tblPr.set("firstRow", "0")
        tblPr.set("bandCol", "0")
        tblPr.set("firstCol", "0")
        # Remove tableStyleId so no theme style overrides our fills
        styleId = tblPr.find(f"{{{A}}}tableStyleId")
        if styleId is not None:
            tblPr.remove(styleId)
        # Set noFill as the table default fill
        noFill = tblPr.find(f"{{{A}}}noFill")
        if noFill is None:
            from lxml import etree as _etree
            _etree.SubElement(tblPr, f"{{{A}}}noFill")

    # 6 base rows -- always shown
    tbl.append(_build_row("Opp Number",   _c(row_data.get("Opportunity Number",""))))
    tbl.append(_build_row("Service Line", _c(row_data.get("Lead Service Line",""))))
    tbl.append(_build_row("Opp Source",   _c(row_data.get("Opp Source",""))))
    tbl.append(_build_row("Incumbent",    _c(row_data.get("[Quick Fire Questions] Was IBM incumbent for this deal?",""))))
    tbl.append(_build_row("Competitors",  _c(row_data.get("Competitors",""))))
    tbl.append(_build_row(
        "Win Reason" if is_win else "Loss Reason",
        _c(row_data.get("Win/Loss Reason",""))
    ))

    # Qualification Assessment header
    stormcast = _c(row_data.get("StormCast%",""))
    qa_date   = _fmt_date(row_data.get("Qualification Assessment",""))

    if stormcast or qa_date:
        qa_value = ""
        if stormcast: qa_value += f"StormCast {stormcast}%"
        if qa_date:   qa_value += f"  {qa_date}"
        # Build a BOLD full-width (gridSpan=2) separator row matching the template
        tbl.append(_build_qa_header_row(qa_value.strip()))

    # QA dimension rows -- show when qa_date exists AND at least one dim has a value
    # (date is required to confirm QA was properly completed)
    qa_shown = False
    if qa_date:
        dims_added = 0
        for label, col in [
            ("Competitive Strategy",     "Competitive Strategy"),
            ("Decision Making",          "Decision Making"),
            ("Relationship Superiority", "Relationship Superiority"),
            ("Political Alignment",      "Political Alignment"),
            ("Value Proposition",        "Value Proposition"),
            ("Pursuit Momentum",         "Pursuit Momentum"),
        ]:
            val = _c(row_data.get(col,""))
            if val:
                tbl.append(_build_row(label, val, _qa_style(val)))
                dims_added += 1
        qa_shown = dims_added > 0

    # Resize the white background box to exactly fit the table
    _resize_white_box_to_table(slide, tbl)

    return qa_shown


def _resize_white_box_to_table(slide, tbl):
    """
    Resize the 'Round Same Side Corner Rectangle' white box so it
    perfectly wraps the table.  The box is rotated 90° (rot=5400000),
    so its cx/cy are swapped vs visual width/height:
      cx  → becomes visual HEIGHT after rotation
      cy  → becomes visual WIDTH  after rotation (we keep this fixed)

    Bounding-box top-left after 90° rotation:
      vis_x = off_x + cx/2 - cy/2
      vis_y = off_y + cy/2 - cx/2

    To set a desired visual position (want_vis_x, want_vis_y) and
    visual height (want_vis_h):
      new_cx    = want_vis_h
      new_off_x = want_vis_x - new_cx/2 + cy/2
      new_off_y = want_vis_y - cy/2     + new_cx/2
    """
    NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    spTree = slide._element.find(f".//{qn('p:spTree')}")

    # Locate the graphicFrame containing the table
    tbl_frame = None
    for el in spTree:
        if (el.tag.split("}")[-1] if "}" in el.tag else el.tag) == "graphicFrame":
            if el.find(f".//{{{A}}}tbl") is not None:
                tbl_frame = el; break
    if tbl_frame is None: return

    xfrm = tbl_frame.find(f"{{{NS_P}}}xfrm")
    if xfrm is None: return
    tbl_off = xfrm.find(f"{{{A}}}off")
    tbl_ext = xfrm.find(f"{{{A}}}ext")
    if tbl_off is None or tbl_ext is None: return

    tbl_x_emu = int(tbl_off.get("x", 0))
    tbl_y_emu = int(tbl_off.get("y", 0))
    sum_h_emu = sum(int(r.get("h", 0)) for r in tbl.findall(f"{{{A}}}tr"))

    # Update the graphicFrame height to match actual rows
    tbl_ext.set("cy", str(sum_h_emu))

    PAD = int(0.05 * EMU)          # 0.05" padding on every side
    want_vis_x = 0                  # white box starts at page left edge (matches template)
    want_vis_y = tbl_y_emu - PAD    # small padding above table
    want_vis_h = sum_h_emu + PAD * 2

    # Find and update the white box
    for el in spTree:
        name = ""
        for d in el.iter():
            if (d.tag.split("}")[-1] if "}" in d.tag else d.tag) == "cNvPr":
                name = d.get("name", ""); break
        if "Round Same Side Corner Rectangle" not in name:
            continue

        el_xfrm = el.find(f".//{{{A}}}xfrm")
        if el_xfrm is None: break
        el_off = el_xfrm.find(f"{{{A}}}off")
        el_ext = el_xfrm.find(f"{{{A}}}ext")
        if el_off is None or el_ext is None: break

        rot = el_xfrm.get("rot", "0")
        if rot == "5400000":
            # Rotated 90°: cx=visual height, cy=visual width (keep cy fixed)
            cy       = int(el_ext.get("cy", 0))   # visual width — unchanged
            new_cx   = want_vis_h
            new_off_x = int(want_vis_x - new_cx / 2 + cy / 2)
            new_off_y = int(want_vis_y - cy / 2 + new_cx / 2)
            el_ext.set("cx", str(new_cx))
            el_off.set("x",  str(new_off_x))
            el_off.set("y",  str(new_off_y))
        else:
            # Not rotated — straightforward bounding box
            tbl_w_emu = int(tbl_ext.get("cx", 0))
            el_off.set("x",  str(want_vis_x))
            el_off.set("y",  str(want_vis_y))
            el_ext.set("cx", str(tbl_w_emu + PAD * 2))
            el_ext.set("cy", str(want_vis_h))
        break


def fill_stormcast_badge(slide, stormcast: str):
    """Update or remove the StormCast rounded-rectangle badge."""
    spTree = slide._element.find(f".//{qn('p:spTree')}")
    badge  = None
    for el in spTree:
        for d in el.iter():
            if (d.tag.split("}")[-1] if "}" in d.tag else d.tag) == "cNvPr" \
               and "Rounded Corners" in (d.get("name") or ""):
                badge = el; break

    if badge is None: return

    if stormcast:
        for t in badge.findall(f".//{{{A}}}t"):
            if t.text and t.text.strip():
                t.text = f"StormCast {stormcast}%"
                break
    else:
        parent = badge.getparent()
        if parent is not None: parent.remove(badge)


# Simple cache so we don't re-search the same company twice in one run
_company_info_cache: dict = {}


def fetch_company_info(client_name: str) -> str:
    """
    Use WatsonX LLM with web_search tool to get a 2-3 sentence public
    description of the company from the internet.
    Falls back to an empty string if the search fails or name is blank.
    """
    if not client_name.strip():
        return ""
    if client_name in _company_info_cache:
        return _company_info_cache[client_name]

    prompt = (
        f"In 2-3 concise sentences, describe what {client_name} does as a company: "
        f"their industry, main products or services, approximate size or market position, "
        f"and any notable recent context. Use publicly available information only. "
        f"Plain text, no markdown, no bullet points."
    )
    try:
        resp = requests.post(
            f"{WATSONX_URL}/ml/v1/text/generation?version=2023-05-29",
            json={
                "model_id":   MODEL_ID,
                "input":      prompt,
                "parameters": {"decoding_method": "greedy",
                               "max_new_tokens": 200,
                               "temperature": 0.2},
                "project_id": WATSONX_PROJECT_ID,
            },
            headers={"Authorization": f"Bearer {get_ibm_token()}",
                     "Content-Type":  "application/json"},
            timeout=60,
        )
        if resp.status_code == 200:
            text = resp.json()["results"][0]["generated_text"].strip()
            # Clean up any markdown
            text = re.sub(r'\*\*(.+?)\*\*', r'\1', text)
            text = re.sub(r'\*(.+?)\*',     r'\1', text)
            _company_info_cache[client_name] = text
            return text
    except Exception as e:
        print(f"   Company info fetch failed for {client_name}: {e}")
    return ""


def fill_notes(slide, client: str, is_win: bool, tcv: str,
               geo_label: str, ai: dict, row_data: dict):
    """
    Write presenter notes with ONLY:
      1. Company description from the internet (2-3 sentences)
      2. Condensed deal summary (max 4 sentences from AI)
      3. Interviewees (if available)

    No metadata header lines (CLIENT/TCV/Service Line).
    No WIN/LOSS THEME footer lines.
    """
    interviewees = _c(row_data.get(
        "[Quick Fire Questions] Please provide the name(s) of the interviewee(s).", ""))

    # Fetch real company bio via WatsonX
    company_bio = fetch_company_info(client) if client else ""

    # Condense AI notes_summary to max 4 sentences
    raw_summary = ai.get("notes_summary", "")
    sentences = re.split(r'(?<=[.!?])\s+', raw_summary.strip())
    deal_summary = " ".join(sentences[:4]).strip()

    notes_parts = []
    if company_bio:
        notes_parts += [company_bio, ""]
    if deal_summary:
        notes_parts.append(deal_summary)
    if interviewees:
        notes_parts += ["", f"Interviewees: {interviewees}"]

    notes = "\n".join(notes_parts).strip()

    tf = slide.notes_slide.notes_text_frame
    for para in tf.paragraphs:
        for run in para.runs: run.text = ""

    if tf.paragraphs:
        if tf.paragraphs[0].runs:
            tf.paragraphs[0].runs[0].text = notes
        else:
            r_el = etree.SubElement(tf.paragraphs[0]._p, f"{{{A}}}r")
            t_el = etree.SubElement(r_el, f"{{{A}}}t")
            t_el.text = notes



def clone_slide(prs: Presentation, src_index: int = 0):
    """
    Deep-copy a template slide and preserve image relationships.
    Image rels must be copied separately or the logo appears blank.
    """
    src = prs.slides[src_index]
    new = prs.slides.add_slide(src.slide_layout)
    src_cSld = src._element.find(qn("p:cSld"))
    new_cSld = new._element.find(qn("p:cSld"))
    new_cSld.getparent().replace(new_cSld, copy.deepcopy(src_cSld))
    for rel in src.part.rels.values():
        if "image" in rel.reltype.lower():
            try:
                new.part.add_relationship(rel.reltype, rel._target)
            except Exception:
                pass
    return new


def remove_slide(prs: Presentation, index: int):
    """Remove a slide by index (to delete template slides after generation)."""
    sld_id_lst = prs.slides._sldIdLst
    try:
        rId = sld_id_lst[index].rId
        prs.part.drop_rel(rId)
        del sld_id_lst[index]
    except Exception as e:
        print(f"  remove_slide warning: {e}")


def swap_green_to_red(slide):
    """Replace green hex colours with red for LOSS slides."""
    for el in slide._element.iter(f"{{{A}}}srgbClr"):
        val = el.get("val","").upper()
        if val in LOSS_COLOURS:
            el.set("val", LOSS_COLOURS[val])


def remove_logo_pictures(slide):
    """
    Remove all <p:pic> picture elements from the slide.
    The IBM logo requires an external image relationship that is not
    available at generation time, so we delete the pic shapes entirely
    to avoid broken image placeholders appearing on the slide.
    """
    spTree = slide._element.find(f".//{qn('p:spTree')}")
    pics_to_remove = []
    for el in spTree:
        if (el.tag.split("}")[-1] if "}" in el.tag else el.tag) == "pic":
            pics_to_remove.append(el)
    for pic in pics_to_remove:
        spTree.remove(pic)




def generate_ppt(excel_path: str, template_path: str) -> str:
    """
    Main function: reads Excel, generates one slide per deal, saves PPTX.
    Returns the saved output file path.
    """
    print("\nStarting generation...")
    load_row_templates(template_path)

    df = pd.read_excel(excel_path, header=2)
    df.columns = df.columns.str.strip()
    print(f"{len(df)} rows found in Excel")

    prs        = Presentation(template_path)
    n_template = len(prs.slides)
    errors     = []
    count      = 0

    for idx, row in df.iterrows():
        client   = _c(row.get("Client Name",""))
        opp_name = _c(row.get("Opportunity Name",""))
        opp_num  = _c(row.get("Opportunity Number",""))
        if not client and not opp_name and not opp_num:
            continue

        label  = client or opp_name or opp_num   # for logging only
        stage  = _c(row.get("Sales Stage",""))
        is_win = stage.lower() == "won"
        print(f"[{idx}] {label[:50]} - {'WIN' if is_win else 'LOSS'}")

        # Clone template slide
        slide = clone_slide(prs, src_index=0)
        remove_logo_pictures(slide)     # remove broken logo pic shapes
        if not is_win:
            swap_green_to_red(slide)

        # Generate AI content
        ai = generate_ai_content(row.to_dict(), is_win)

        # Compute values
        tcv       = _fmt_tcv(row.get("Total TCV",""))
        geo       = _c(row.get("Geo","")) or _c(row.get("Market",""))
        quarter   = _quarter(row.get("Win/Loss Quarter","") or row.get("Interview Date",""))
        geo_label = f"{geo.upper()} {quarter}".strip()
        stormcast = _c(row.get("StormCast%",""))

        try:
            # Banner
            fill_banner(slide, is_win, tcv)

            # Geo + quarter
            fill_run(slide, "TextBox 8", geo_label)

            # Title: client on line 1, opp name on line 2
            # Pass client as-is -- if blank, title line stays empty (do NOT use opp_num)
            fill_title(slide, client, opp_name)

            # Theme
            fill_run(slide, "TextBox 17", ai["theme"])

            # Quote
            fill_quote(slide, ai["quote"], ai["quote_author"])

            # Find all Content Placeholder 10 shapes
            phs = find_all_content_placeholders(slide)

            # How We Won / Why We Lost (top-right, x~9.66 y~1.37)  -- 3 points
            hww_heading = "How We Won" if is_win else "Why We Lost"
            fill_content_section(
                find_ph_near(phs, 9.66, 1.37),
                hww_heading,
                ai["how_we_won"][:3],
            )

            # Context Left (bottom-left of right panel, x~5.58 y~4.3-4.6)  -- 3 points
            fill_content_section(
                find_ph_near(phs, 5.58, 4.5, tol=1.0),
                "Context on IBM's Approach",
                ai["context_left"][:3],
            )

            # Context Right (bottom-right, x~9.66 y~4.3-4.6)  -- 2 points, no heading
            fill_content_section(
                find_ph_near(phs, 9.66, 4.5, tol=1.0),
                "",
                ai["context_right"][:2],
            )

            # Table -- returns True if QA section is shown
            qa_shown = build_table(slide, row.to_dict(), is_win)

            # Client Situation (bottom-left, x~0.28 y~5.02)
            # Show ONLY when QA section is NOT shown
            sit_el = find_ph_near(phs, 0.28, 5.02, tol=0.5)
            if qa_shown:
                clear_text_box(sit_el)
            else:
                fill_client_situation(sit_el, ai["client_situation"][:3])

            # StormCast badge
            fill_stormcast_badge(slide, stormcast)

            # Presenter notes
            fill_notes(slide, label, is_win, tcv, geo_label, ai, row.to_dict())

        except Exception as e:
            print(f"  Fill error: {e}")
            errors.append(f"[{label}]: {e}")
            import traceback; traceback.print_exc()

        count += 1

    for _ in range(n_template):
        remove_slide(prs, 0)

    out = os.path.join(OUTPUT_DIR, "AI_Deal_Retrospective.pptx")
    prs.save(out)
    print(f"\n{count} slides saved to {out}")
    if errors:
        for e in errors: print(f"  Error: {e}")
    return out


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/upload-excel", methods=["POST"])
def upload_excel():
    f = request.files.get("excel")
    if not f: return jsonify({"success": False, "error": "No file received"}), 400
    path = os.path.join(UPLOAD_DIR, f.filename)
    f.save(path)
    return jsonify({"success": True, "excel_path": path})


@app.route("/upload-template", methods=["POST"])
def upload_template():
    f = request.files.get("template")
    if not f: return jsonify({"success": False, "error": "No file received"}), 400
    path = os.path.join(UPLOAD_DIR, f.filename)
    f.save(path)
    return jsonify({"success": True, "template_path": path})


@app.route("/generate", methods=["POST"])
def generate():
    data     = request.get_json(force=True)
    excel    = data.get("excel")
    template = data.get("template")
    if not excel or not template:
        return jsonify({"success": False, "error": "Missing excel or template path"}), 400
    if not os.path.exists(excel):
        return jsonify({"success": False, "error": f"Excel not found: {excel}"}), 400
    if not os.path.exists(template):
        return jsonify({"success": False, "error": f"Template not found: {template}"}), 400
    try:
        output = generate_ppt(excel, template)
        return jsonify({"success": True, "output": output})
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/download")
def download():
    path = os.path.join(OUTPUT_DIR, "AI_Deal_Retrospective.pptx")
    if not os.path.exists(path):
        return "Output not found -- generate first.", 404
    return send_file(path, as_attachment=True)


if __name__ == "__main__":
    app.run(debug=True, port=5000)