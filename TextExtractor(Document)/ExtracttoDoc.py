#!/usr/bin/env python3
"""
DocuMind — Beautiful Document Intelligence GUI
Run: python doc_extractor_gui.py
Then open: http://localhost:5050
"""

import os, sys, re, json, hashlib, time, threading, shutil, base64, io
from pathlib import Path
from datetime import datetime
from collections import Counter
import mimetypes

from flask import Flask, request, jsonify, send_file, render_template_string
from flask_socketio import SocketIO, emit

# ── install missing libs silently ────────────────────────────────────────────
def _try(pkg, name=None):
    import importlib
    try: importlib.import_module(name or pkg); return True
    except ImportError:
        os.system(f"{sys.executable} -m pip install {pkg} --break-system-packages -q")
        try: importlib.import_module(name or pkg); return True
        except: return False

_try("pypdf");  _try("python-docx","docx");  _try("openpyxl")
_try("python-pptx","pptx");  _try("pandas");  _try("chardet")
_try("Pillow","PIL");  _try("pytesseract");  _try("tabulate")

app = Flask(__name__)
app.config["SECRET_KEY"] = "documind-secret-2024"
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024
socketio = SocketIO(app, cors_allowed_origins="*", async_mode="threading")

UPLOAD_DIR = Path("documind_uploads");  UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR = Path("documind_outputs");  OUTPUT_DIR.mkdir(exist_ok=True)
HISTORY_FILE = Path("documind_history.json")

SUPPORTED = {".pdf",".docx",".doc",".xlsx",".xlsm",".xls",".pptx",".ppt",
             ".csv",".tsv",".json",".jsonl",".txt",".log",".md",".markdown",
             ".html",".htm",".xml",".jpg",".jpeg",".png",".gif",".webp",
             ".bmp",".tiff",".tif"}

# ══════════════════════════════════════════════════════════════════════════════
#  EXTRACTION ENGINES
# ══════════════════════════════════════════════════════════════════════════════

def _progress(sid, pct, msg, step=None):
    socketio.emit("progress", {"pct": pct, "msg": msg, "step": step}, room=sid)

def extract_pdf(path, sid=None):
    r = {"type":"PDF","pages":[],"metadata":{},"tables":[],"stats":{},"images":[]}
    try:
        from pypdf import PdfReader
        _progress(sid, 20, "Reading PDF structure…", "parse")
        rd = PdfReader(path)
        m  = rd.metadata or {}
        r["metadata"] = {k.lstrip("/"): str(v) for k,v in m.items() if v}
        r["metadata"]["Total Pages"] = len(rd.pages)
        r["metadata"]["Encrypted"]   = rd.is_encrypted
        total_w = 0
        for i,pg in enumerate(rd.pages):
            _progress(sid, 20+int(60*i/max(len(rd.pages),1)), f"Extracting page {i+1}/{len(rd.pages)}…", "extract")
            txt = pg.extract_text() or ""
            wc  = len(txt.split())
            total_w += wc
            r["pages"].append({"page":i+1,"text":txt.strip(),"words":wc,"chars":len(txt)})
        r["stats"] = {"Total Pages":len(rd.pages),"Total Words":total_w,
                      "Avg Words/Page":round(total_w/max(len(rd.pages),1),1)}
        try:
            import pdfplumber
            with pdfplumber.open(path) as pdf:
                for pn,pg in enumerate(pdf.pages,1):
                    for tbl in (pg.extract_tables() or []):
                        r["tables"].append({"page":pn,"data":tbl})
        except: pass
    except Exception as e: r["error"] = str(e)
    return r

def extract_docx(path, sid=None):
    r = {"type":"DOCX","paragraphs":[],"tables":[],"metadata":{},"stats":{},"headings":[]}
    try:
        from docx import Document
        _progress(sid, 25, "Parsing DOCX structure…", "parse")
        doc = Document(path)
        p   = doc.core_properties
        r["metadata"] = {"Title":p.title or "","Author":p.author or "",
                         "Subject":p.subject or "","Created":str(p.created or ""),
                         "Modified":str(p.modified or ""),"Revision":p.revision or ""}
        tw = 0
        for para in doc.paragraphs:
            if not para.text.strip(): continue
            wc = len(para.text.split()); tw += wc
            r["paragraphs"].append({"style":para.style.name,"text":para.text.strip(),
                                    "bold":any(rn.bold for rn in para.runs),"words":wc})
            if "Heading" in para.style.name:
                lvl = int(re.search(r'\d', para.style.name).group()) if re.search(r'\d', para.style.name) else 1
                r["headings"].append({"level":lvl,"text":para.text.strip()})
        for tbl in doc.tables:
            rows = [[c.text.strip() for c in row.cells] for row in tbl.rows]
            r["tables"].append(rows)
        r["stats"] = {"Paragraphs":len(r["paragraphs"]),"Tables":len(r["tables"]),
                      "Headings":len(r["headings"]),"Total Words":tw}
    except Exception as e: r["error"] = str(e)
    return r

def extract_xlsx(path, sid=None):
    r = {"type":"XLSX","sheets":[],"metadata":{},"stats":{}}
    try:
        import pandas as pd
        _progress(sid, 20, "Opening workbook…", "parse")
        xl = pd.ExcelFile(path)
        total_r = 0
        for i,sh in enumerate(xl.sheet_names):
            _progress(sid, 20+int(60*i/max(len(xl.sheet_names),1)), f"Reading sheet: {sh}…", "extract")
            df = pd.read_excel(path, sheet_name=sh)
            total_r += len(df)
            r["sheets"].append({"name":sh,"rows":len(df),"columns":list(df.columns.astype(str)),
                                 "preview":df.head(50).fillna("").to_dict("records"),
                                 "dtypes":df.dtypes.astype(str).to_dict(),
                                 "nulls":df.isnull().sum().to_dict(),
                                 "describe":df.describe(include="all").fillna("").to_dict() if len(df)>0 else {}})
        r["stats"] = {"Total Sheets":len(xl.sheet_names),"Total Rows":total_r}
        try:
            from openpyxl import load_workbook
            wb = load_workbook(path, read_only=True)
            p2 = wb.properties
            r["metadata"] = {"Title":str(p2.title or ""),"Author":str(p2.creator or ""),
                              "Created":str(p2.created or ""),"Modified":str(p2.modified or "")}
        except: pass
    except Exception as e: r["error"] = str(e)
    return r

def extract_pptx(path, sid=None):
    r = {"type":"PPTX","slides":[],"metadata":{},"stats":{}}
    try:
        from pptx import Presentation
        _progress(sid, 20, "Loading presentation…", "parse")
        prs = Presentation(path)
        p   = prs.core_properties
        r["metadata"] = {"Title":p.title or "","Author":p.author or "","Slides":len(prs.slides),
                         "Created":str(p.created or ""),"Modified":str(p.modified or "")}
        tw = 0
        for i,slide in enumerate(prs.slides,1):
            _progress(sid, 20+int(60*i/max(len(prs.slides),1)), f"Slide {i}/{len(prs.slides)}…", "extract")
            texts,notes = [],""
            for shp in slide.shapes:
                if shp.has_text_frame:
                    for para in shp.text_frame.paragraphs:
                        t = para.text.strip()
                        if t: texts.append(t)
            if slide.has_notes_slide:
                notes = "\n".join(p.text.strip() for p in slide.notes_slide.notes_text_frame.paragraphs if p.text.strip())
            wc = sum(len(t.split()) for t in texts); tw += wc
            r["slides"].append({"slide":i,"title":texts[0] if texts else "(no title)",
                                 "text":texts,"notes":notes,"words":wc,"shapes":len(slide.shapes)})
        r["stats"] = {"Total Slides":len(prs.slides),"Total Words":tw,
                      "Avg Words/Slide":round(tw/max(len(prs.slides),1),1)}
    except Exception as e: r["error"] = str(e)
    return r

def extract_csv(path, sid=None):
    r = {"type":"CSV","metadata":{},"stats":{}}
    try:
        import pandas as pd, chardet
        _progress(sid, 20, "Detecting encoding…", "parse")
        with open(path,"rb") as f: enc = chardet.detect(f.read(10000))["encoding"] or "utf-8"
        sep = "\t" if path.endswith(".tsv") else ","
        df  = pd.read_csv(path, encoding=enc, sep=sep, low_memory=False)
        r["metadata"] = {"Encoding":enc,"Shape":f"{len(df)} × {len(df.columns)}","Separator":"TAB" if sep=="\t" else "COMMA"}
        r["columns"]  = list(df.columns.astype(str))
        r["dtypes"]   = df.dtypes.astype(str).to_dict()
        r["nulls"]    = df.isnull().sum().to_dict()
        r["preview"]  = df.head(100).fillna("").to_dict("records")
        r["stats"]    = {"Rows":len(df),"Columns":len(df.columns),
                         "Null Cells":int(df.isnull().sum().sum()),
                         "Duplicates":int(df.duplicated().sum())}
        r["describe"] = df.describe(include="all").fillna("").to_dict()
    except Exception as e: r["error"] = str(e)
    return r

def extract_json(path, sid=None):
    r = {"type":"JSON","content":None,"structure":{},"stats":{}}
    try:
        import chardet
        _progress(sid, 20, "Parsing JSON…", "parse")
        with open(path,"rb") as f: raw = f.read()
        enc  = chardet.detect(raw)["encoding"] or "utf-8"
        text = raw.decode(enc)
        if path.endswith(".jsonl"):
            lines   = [l.strip() for l in text.splitlines() if l.strip()]
            records = []
            for ln in lines[:1000]:
                try: records.append(json.loads(ln))
                except: pass
            r["type"]    = "JSONL"
            r["content"] = records
            r["stats"]   = {"Total Lines":len(lines),"Parsed Records":len(records)}
        else:
            data = json.loads(text)
            r["content"] = data
            r["stats"]   = {"Type":type(data).__name__,"Keys/Items":len(data) if isinstance(data,(dict,list)) else "N/A","Size (bytes)":len(text)}
    except Exception as e: r["error"] = str(e)
    return r

def extract_txt(path, sid=None):
    r = {"type":"TXT","content":"","lines":[],"stats":{},"top_words":{}}
    try:
        import chardet
        _progress(sid, 30, "Reading text…", "parse")
        with open(path,"rb") as f: raw = f.read()
        enc  = chardet.detect(raw)["encoding"] or "utf-8"
        text = raw.decode(enc, errors="replace")
        lines = text.splitlines()
        words = text.split()
        r["metadata"] = {"Encoding":enc}
        r["content"]  = text[:100000]
        r["lines"]    = lines[:500]
        r["stats"]    = {"Lines":len(lines),"Words":len(words),"Characters":len(text),
                         "Blank Lines":sum(1 for l in lines if not l.strip())}
        freq = Counter(w.lower().strip(".,;:!?\"'") for w in words if len(w)>3)
        r["top_words"] = dict(freq.most_common(20))
    except Exception as e: r["error"] = str(e)
    return r

def extract_image(path, sid=None):
    r = {"type":"IMAGE","ocr_text":"","metadata":{},"stats":{},"thumbnail":""}
    try:
        from PIL import Image as PILImage
        import pytesseract
        _progress(sid, 20, "Loading image…", "parse")
        img = PILImage.open(path)
        r["metadata"] = {"Format":img.format or Path(path).suffix.upper(),"Mode":img.mode,
                         "Size":f"{img.width}×{img.height} px","Width":img.width,"Height":img.height}
        try:
            exif = img._getexif() or {}
            from PIL.ExifTags import TAGS
            for tid,val in exif.items():
                tag = TAGS.get(tid,tid)
                if isinstance(val,(str,int,float)): r["metadata"][f"EXIF:{tag}"] = str(val)
        except: pass
        # thumbnail
        thumb = img.copy(); thumb.thumbnail((400,400))
        buf = io.BytesIO(); thumb.save(buf, format="PNG"); buf.seek(0)
        r["thumbnail"] = "data:image/png;base64,"+base64.b64encode(buf.read()).decode()
        _progress(sid, 55, "Running OCR…", "ocr")
        ocr  = pytesseract.image_to_string(img)
        data = pytesseract.image_to_data(img, output_type=pytesseract.Output.DICT)
        confs = [c for c in data["conf"] if c != -1]
        r["ocr_text"] = ocr.strip()
        r["stats"]    = {"Words Detected":len(ocr.split()),"Avg OCR Confidence":
                         f"{sum(confs)/max(len(confs),1):.1f}%" if confs else "N/A"}
    except Exception as e: r["error"] = str(e)
    return r

def extract_html(path, sid=None):
    r = {"type":"HTML","text":"","structure":{},"links":[],"stats":{}}
    try:
        try: from bs4 import BeautifulSoup
        except: _try("beautifulsoup4","bs4"); from bs4 import BeautifulSoup
        _progress(sid, 30, "Parsing HTML…", "parse")
        with open(path,"r",errors="replace") as f: raw = f.read()
        soup = BeautifulSoup(raw,"html.parser")
        for tag in soup(["script","style"]): tag.decompose()
        text  = soup.get_text(separator="\n")
        lines = [l.strip() for l in text.splitlines() if l.strip()]
        r["text"]  = "\n".join(lines[:2000])
        tags  = [t.name for t in soup.find_all()]
        r["structure"] = dict(Counter(tags).most_common(20))
        r["title"]  = (soup.find("title") or type("",(),{"text":""})()).text.strip()
        r["links"]  = [a.get("href","") for a in soup.find_all("a",href=True)][:50]
        r["stats"]  = {"Tags":len(tags),"Unique Tags":len(set(tags)),"Lines":len(lines),"Links":len(r["links"])}
    except Exception as e: r["error"] = str(e)
    return r

EXTRACTORS = {
    ".pdf":extract_pdf, ".docx":extract_docx, ".doc":extract_docx,
    ".xlsx":extract_xlsx, ".xlsm":extract_xlsx, ".xls":extract_xlsx,
    ".pptx":extract_pptx, ".ppt":extract_pptx,
    ".csv":extract_csv, ".tsv":extract_csv,
    ".json":extract_json, ".jsonl":extract_json,
    ".txt":extract_txt, ".log":extract_txt, ".md":extract_txt,
    ".html":extract_html, ".htm":extract_html, ".xml":extract_html,
    ".jpg":extract_image, ".jpeg":extract_image, ".png":extract_image,
    ".gif":extract_image, ".webp":extract_image, ".bmp":extract_image,
    ".tiff":extract_image, ".tif":extract_image,
}

def get_keywords(data):
    text = ""
    dt   = data.get("type","")
    if dt == "PDF":
        text = " ".join(p["text"] for p in data.get("pages",[]))
    elif dt == "DOCX":
        text = " ".join(p["text"] for p in data.get("paragraphs",[]))
    elif dt == "PPTX":
        text = " ".join(t for s in data.get("slides",[]) for t in s.get("text",[]))
    elif dt in ("TXT","IMAGE"):
        text = data.get("content","") or data.get("ocr_text","")
    elif dt == "HTML":
        text = data.get("text","")
    if not text: return []
    freq = Counter(w.lower().strip(".,;:!?\"'()[]{}") for w in text.split()
                   if len(w)>4 and w.isalpha())
    stop = {"there","their","where","which","about","would","could","should","these",
            "those","other","after","before","under","above","between","through","because",
            "since","while","every","being","having","doing","going","getting","making"}
    return [{"word":w,"count":c} for w,c in freq.most_common(30) if w not in stop]

def load_history():
    if HISTORY_FILE.exists():
        try: return json.loads(HISTORY_FILE.read_text())
        except: return []
    return []

def save_history(entry):
    h = load_history()
    h = [x for x in h if x.get("name") != entry["name"]]
    h.insert(0, entry)
    HISTORY_FILE.write_text(json.dumps(h[:20], indent=2))

# ══════════════════════════════════════════════════════════════════════════════
#  EXPORT ENGINES
# ══════════════════════════════════════════════════════════════════════════════

def export_md(data, fname):
    dt   = data.get("type","?")
    lines = [f"# 📄 {fname}",
             f"> **Type:** {dt} | **Extracted:** {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",""]
    m = data.get("metadata",{})
    if m:
        lines += ["## Metadata","| Field | Value |","| --- | --- |"]
        for k,v in m.items():
            lines.append(f"| {k} | {str(v)[:200]} |")
        lines.append("")
    s = data.get("stats",{})
    if s:
        lines += ["## Statistics","| Metric | Value |","| --- | --- |"]
        for k,v in s.items(): lines.append(f"| {k} | {v} |")
        lines.append("")
    if dt == "PDF":
        lines.append("## Content")
        for pg in data.get("pages",[]):
            if pg["text"]: lines += [f"### Page {pg['page']}",pg["text"],""]
    elif dt == "DOCX":
        lines.append("## Content")
        for p in data.get("paragraphs",[]): lines += [p["text"],""]
        for i,tbl in enumerate(data.get("tables",[]),1):
            if tbl:
                lines += [f"### Table {i}","| "+" | ".join(tbl[0])+" |","| "+" | ".join("---" for _ in tbl[0])+" |"]
                for row in tbl[1:]: lines.append("| "+" | ".join(str(c).replace("|","│") for c in row)+" |")
                lines.append("")
    elif dt == "PPTX":
        lines.append("## Slides")
        for sl in data.get("slides",[]):
            lines += [f"### Slide {sl['slide']}: {sl['title']}"]
            for t in sl["text"][1:]: lines.append(f"- {t}")
            if sl["notes"]: lines.append(f"\n> Notes: {sl['notes']}")
            lines.append("")
    elif dt == "XLSX":
        for sh in data.get("sheets",[]):
            cols = sh["columns"]; rows = sh["preview"]
            lines += [f"## Sheet: {sh['name']}","| "+" | ".join(str(c) for c in cols)+" |",
                      "| "+" | ".join("---" for _ in cols)+" |"]
            for row in rows[:50]: lines.append("| "+" | ".join(str(row.get(c,"")).replace("|","│") for c in cols)+" |")
            lines.append("")
    elif dt == "CSV":
        cols = data.get("columns",[]); rows = data.get("preview",[])
        lines += ["## Data","| "+" | ".join(str(c) for c in cols)+" |",
                  "| "+" | ".join("---" for _ in cols)+" |"]
        for row in rows[:100]: lines.append("| "+" | ".join(str(row.get(c,"")).replace("|","│") for c in cols)+" |")
        lines.append("")
    elif dt in ("TXT","IMAGE"):
        lines += ["## Content", data.get("content","") or data.get("ocr_text","")]
    elif dt == "JSON":
        lines += ["## Content","```json",json.dumps(data.get("content","")if not isinstance(data.get("content"),list) else data.get("content",[])[:5],indent=2,ensure_ascii=False)[:8000],"```"]
    return "\n".join(lines)

def export_html_report(data, fname):
    kw = get_keywords(data)
    kw_html = "".join(f'<span class="kw" style="font-size:{12+min(k["count"],8)}px">{k["word"]}</span>' for k in kw[:25])
    stats_html = "".join(f'<div class="stat-card"><div class="sv">{v}</div><div class="sk">{k}</div></div>' for k,v in data.get("stats",{}).items())
    meta_rows  = "".join(f"<tr><td>{k}</td><td>{str(v)[:300]}</td></tr>" for k,v in data.get("metadata",{}).items() if v)
    dt = data.get("type","")

    content_html = ""
    if dt == "PDF":
        for pg in data.get("pages",[]):
            if pg["text"]:
                content_html += f'<div class="page-block"><div class="page-num">Page {pg["page"]} · {pg["words"]} words</div><div class="page-text">{pg["text"][:2000]}</div></div>'
    elif dt == "DOCX":
        for p in data.get("paragraphs",[]):
            cls = "heading" if "Heading" in p.get("style","") else "para"
            content_html += f'<div class="{cls}">{p["text"][:500]}</div>'
    elif dt == "PPTX":
        for sl in data.get("slides",[]):
            content_html += f'<div class="slide-block"><div class="slide-num">Slide {sl["slide"]}</div><div class="slide-title">{sl["title"]}</div>'
            for t in sl["text"][1:]: content_html += f'<div class="bullet">• {t}</div>'
            content_html += '</div>'
    elif dt in ("TXT","IMAGE"):
        txt = (data.get("content","") or data.get("ocr_text",""))[:5000]
        content_html = f'<pre class="raw-text">{txt}</pre>'
    elif dt == "CSV":
        cols = data.get("columns",[]); rows = data.get("preview",[])[:30]
        th = "".join(f"<th>{c}</th>" for c in cols)
        tr = "".join("<tr>"+"".join(f"<td>{str(row.get(c,''))[:50]}</td>" for c in cols)+"</tr>" for row in rows)
        content_html = f'<div class="tbl-wrap"><table><thead><tr>{th}</tr></thead><tbody>{tr}</tbody></table></div>'

    thumb = ""
    if dt == "IMAGE" and data.get("thumbnail"):
        thumb = f'<div class="thumb-wrap"><img src="{data["thumbnail"]}" alt="preview"></div>'

    return f"""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8">
<title>DocuMind — {fname}</title>
<style>
:root{{--bg:#0f0f17;--surface:#1a1a2e;--card:#1e1e32;--accent:#00d4aa;--text:#e8eaf0;--muted:#6b7194;--border:#2a2a45}}
*{{box-sizing:border-box;margin:0;padding:0}}body{{background:var(--bg);color:var(--text);font-family:'Segoe UI',system-ui,sans-serif;padding:2rem}}
h1{{font-size:1.8rem;color:var(--accent);margin-bottom:.25rem}}
.sub{{color:var(--muted);font-size:.85rem;margin-bottom:2rem}}
.grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:1rem;margin-bottom:2rem}}
.stat-card{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:1rem;text-align:center}}
.sv{{font-size:1.6rem;font-weight:700;color:var(--accent)}}.sk{{font-size:.75rem;color:var(--muted);margin-top:.3rem}}
.section{{background:var(--surface);border:1px solid var(--border);border-radius:12px;padding:1.5rem;margin-bottom:1.5rem}}
.section h2{{font-size:1rem;color:var(--accent);margin-bottom:1rem;letter-spacing:.05em;text-transform:uppercase}}
table{{width:100%;border-collapse:collapse;font-size:.85rem}}
th{{background:var(--bg);color:var(--muted);padding:.5rem .75rem;text-align:left;border-bottom:1px solid var(--border)}}
td{{padding:.45rem .75rem;border-bottom:1px solid var(--border);color:var(--text)}}
.kw{{background:var(--card);border:1px solid var(--border);border-radius:999px;padding:.25rem .75rem;margin:.25rem;display:inline-block;color:var(--accent)}}
.page-block{{border:1px solid var(--border);border-radius:8px;padding:1rem;margin-bottom:1rem}}
.page-num{{font-size:.75rem;color:var(--accent);margin-bottom:.5rem;font-weight:600}}
.page-text{{font-size:.875rem;line-height:1.7;white-space:pre-wrap;color:var(--text)}}
.heading{{font-size:1.1rem;font-weight:700;color:var(--accent);margin:1rem 0 .3rem}}
.para{{font-size:.875rem;line-height:1.7;margin-bottom:.5rem}}
.slide-block{{border:1px solid var(--border);border-radius:8px;padding:1rem;margin-bottom:1rem}}
.slide-num{{font-size:.7rem;color:var(--muted);text-transform:uppercase;letter-spacing:.1em}}
.slide-title{{font-size:1rem;font-weight:600;color:var(--accent);margin:.25rem 0 .5rem}}
.bullet{{font-size:.875rem;margin:.2rem 0;padding-left:.75rem}}
.raw-text{{font-size:.85rem;line-height:1.7;white-space:pre-wrap;font-family:monospace;color:var(--text)}}
.tbl-wrap{{overflow-x:auto}}.thumb-wrap{{text-align:center;margin-bottom:1rem}}.thumb-wrap img{{max-width:100%;border-radius:8px;border:1px solid var(--border)}}
</style></head><body>
<h1>📄 {fname}</h1>
<div class="sub">Type: {dt} &nbsp;·&nbsp; Extracted: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} &nbsp;·&nbsp; Generated by DocuMind</div>
<div class="grid">{stats_html}</div>
{f'<div class="section"><h2>📋 Metadata</h2><table><tbody>{meta_rows}</tbody></table></div>' if meta_rows else ''}
{f'<div class="section"><h2>🔑 Keywords</h2>{kw_html}</div>' if kw_html else ''}
<div class="section"><h2>📄 Content</h2>{thumb}{content_html}</div>
</body></html>"""

# ══════════════════════════════════════════════════════════════════════════════
#  FLASK ROUTES
# ══════════════════════════════════════════════════════════════════════════════

_sessions = {}

@app.route("/")
def index():
    return render_template_string(HTML_TEMPLATE)

@app.route("/api/upload", methods=["POST"])
def upload():
    if "file" not in request.files: return jsonify({"error":"No file"}),400
    f    = request.files["file"]
    if not f.filename: return jsonify({"error":"Empty filename"}),400
    ext  = Path(f.filename).suffix.lower()
    if ext not in SUPPORTED: return jsonify({"error":f"Unsupported format: {ext}"}),400
    dest = UPLOAD_DIR / f.filename
    f.save(str(dest))
    size = dest.stat().st_size
    return jsonify({"ok":True,"name":f.filename,"ext":ext.lstrip("."),"size":size,
                    "size_str":f"{size/1048576:.1f} MB" if size>1048576 else f"{size/1024:.0f} KB"})

@socketio.on("extract")
def on_extract(data):
    fname   = data.get("file","")
    ops     = data.get("operations", ["all"])
    sid     = request.sid
    path    = str(UPLOAD_DIR / fname)
    if not os.path.exists(path):
        emit("error", {"msg":"File not found on server"}); return

    def run():
        try:
            ext    = Path(fname).suffix.lower()
            extractor = EXTRACTORS.get(ext, extract_txt)
            _progress(sid, 5, "Starting extraction…", "start")
            result = extractor(path, sid)
            _progress(sid, 85, "Building keyword index…", "keywords")
            result["keywords"] = get_keywords(result)
            result["filename"] = fname
            result["extracted_at"] = datetime.now().isoformat()
            _progress(sid, 95, "Finalizing…", "done")
            _sessions[sid] = result
            save_history({"name":fname,"type":result.get("type","?"),
                          "size":Path(path).stat().st_size,
                          "date":datetime.now().strftime("%Y-%m-%d %H:%M")})
            time.sleep(0.2)
            socketio.emit("result", {"ok":True,"data":_safe_json(result)}, room=sid)
        except Exception as e:
            socketio.emit("error", {"msg":str(e)}, room=sid)

    threading.Thread(target=run, daemon=True).start()

def _safe_json(obj):
    """Convert result to JSON-safe dict (truncate huge text)."""
    if isinstance(obj, dict):
        out = {}
        for k,v in obj.items():
            if isinstance(v, str) and len(v) > 50000:
                out[k] = v[:50000]+"…[truncated]"
            else:
                out[k] = _safe_json(v)
        return out
    elif isinstance(obj, list):
        return [_safe_json(i) for i in obj]
    return obj

@app.route("/api/export", methods=["POST"])
def export_file():
    body   = request.json or {}
    fmt    = body.get("format","md")
    sid    = body.get("sid","")
    result = _sessions.get(sid)
    if not result: return jsonify({"error":"No extraction in session"}),400
    fname  = result.get("filename","document")
    stem   = Path(fname).stem
    if fmt == "md":
        content = export_md(result, fname)
        out_path = OUTPUT_DIR / f"{stem}_extracted.md"
        out_path.write_text(content, encoding="utf-8")
        return send_file(str(out_path), as_attachment=True, download_name=out_path.name, mimetype="text/markdown")
    elif fmt == "json":
        content  = json.dumps(result, indent=2, ensure_ascii=False, default=str)
        out_path = OUTPUT_DIR / f"{stem}_extracted.json"
        out_path.write_text(content, encoding="utf-8")
        return send_file(str(out_path), as_attachment=True, download_name=out_path.name, mimetype="application/json")
    elif fmt == "txt":
        lines = []
        dt = result.get("type","")
        if dt=="PDF":   lines=[p["text"] for p in result.get("pages",[]) if p["text"]]
        elif dt=="DOCX":lines=[p["text"] for p in result.get("paragraphs",[])]
        elif dt=="PPTX":lines=[t for s in result.get("slides",[]) for t in s.get("text",[])]
        elif dt in("TXT","IMAGE"):lines=[result.get("content","") or result.get("ocr_text","")]
        elif dt=="CSV": lines=[str(r) for r in result.get("preview",[])]
        content  = "\n".join(lines)
        out_path = OUTPUT_DIR / f"{stem}_extracted.txt"
        out_path.write_text(content, encoding="utf-8")
        return send_file(str(out_path), as_attachment=True, download_name=out_path.name, mimetype="text/plain")
    elif fmt == "html":
        content  = export_html_report(result, fname)
        out_path = OUTPUT_DIR / f"{stem}_report.html"
        out_path.write_text(content, encoding="utf-8")
        return send_file(str(out_path), as_attachment=True, download_name=out_path.name, mimetype="text/html")
    return jsonify({"error":"Unknown format"}),400

@app.route("/api/history")
def get_history():
    return jsonify(load_history())

@app.route("/api/clear_history", methods=["POST"])
def clear_history():
    HISTORY_FILE.write_text("[]"); return jsonify({"ok":True})

# ══════════════════════════════════════════════════════════════════════════════
#  HTML TEMPLATE
# ══════════════════════════════════════════════════════════════════════════════

HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>DocuMind — Document Intelligence</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/socket.io/4.7.5/socket.io.min.js"></script>
<style>
:root{
  --bg:#080810;--surface:#10101e;--card:#141428;--card2:#1a1a30;
  --accent:#00d4aa;--accent2:#7c6aff;--warn:#f0a500;--danger:#ff4d6d;
  --text:#e2e4f0;--muted:#5a5e7a;--border:#1e1e38;--border2:#2a2a48;
  --radius:12px;--glow:0 0 20px rgba(0,212,170,.12);
}
*{box-sizing:border-box;margin:0;padding:0;-webkit-font-smoothing:antialiased}
html,body{height:100%;background:var(--bg);color:var(--text);font-family:'Segoe UI',system-ui,sans-serif;font-size:14px}
::-webkit-scrollbar{width:5px;height:5px}::-webkit-scrollbar-track{background:transparent}
::-webkit-scrollbar-thumb{background:var(--border2);border-radius:99px}

/* Layout */
.shell{display:grid;grid-template-columns:240px 1fr;grid-template-rows:56px 1fr;height:100vh;overflow:hidden}
.topbar{grid-column:1/3;background:var(--surface);border-bottom:1px solid var(--border);display:flex;align-items:center;padding:0 1.25rem;gap:1rem;z-index:10}
.logo{display:flex;align-items:center;gap:.6rem;font-size:1.1rem;font-weight:700;color:var(--accent)}
.logo-icon{width:30px;height:30px;background:linear-gradient(135deg,var(--accent),var(--accent2));border-radius:8px;display:flex;align-items:center;justify-content:center;font-size:15px}
.topbar-right{margin-left:auto;display:flex;align-items:center;gap:.75rem}
.badge-dot{width:8px;height:8px;background:var(--accent);border-radius:50%;animation:pulse 2s infinite}
@keyframes pulse{0%,100%{opacity:1}50%{opacity:.3}}

.sidebar{background:var(--surface);border-right:1px solid var(--border);padding:1rem .75rem;overflow-y:auto;display:flex;flex-direction:column;gap:.25rem}
.sidebar-section{font-size:.7rem;font-weight:600;color:var(--muted);text-transform:uppercase;letter-spacing:.1em;padding:.75rem .5rem .35rem}
.nav-item{display:flex;align-items:center;gap:.6rem;padding:.55rem .75rem;border-radius:8px;cursor:pointer;transition:all .15s;color:var(--muted);font-size:.875rem;border:none;background:none;width:100%;text-align:left}
.nav-item:hover{background:var(--card2);color:var(--text)}
.nav-item.active{background:rgba(0,212,170,.12);color:var(--accent);font-weight:500}
.nav-item .ni{width:18px;text-align:center;font-size:14px;flex-shrink:0}
.nav-divider{height:1px;background:var(--border);margin:.5rem 0}

.main{overflow-y:auto;padding:1.5rem;display:flex;flex-direction:column;gap:1.25rem}

/* Cards */
.card{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);overflow:hidden}
.card-header{padding:.875rem 1.25rem;border-bottom:1px solid var(--border);display:flex;align-items:center;gap:.6rem;background:var(--card2)}
.card-title{font-size:.8rem;font-weight:600;color:var(--muted);text-transform:uppercase;letter-spacing:.08em}
.card-body{padding:1.25rem}

/* Drop Zone */
.drop-zone{border:1.5px dashed var(--border2);border-radius:var(--radius);padding:3rem 2rem;text-align:center;cursor:pointer;transition:all .2s;background:var(--card2);position:relative}
.drop-zone:hover,.drop-zone.drag-over{border-color:var(--accent);background:rgba(0,212,170,.04);box-shadow:var(--glow)}
.dz-icon{font-size:3rem;display:block;margin-bottom:1rem;transition:transform .2s}
.drop-zone.drag-over .dz-icon{transform:scale(1.15) translateY(-4px)}
.dz-title{font-size:1.05rem;font-weight:600;color:var(--text);margin-bottom:.3rem}
.dz-sub{font-size:.8rem;color:var(--muted);margin-bottom:1.25rem}
.dz-formats{display:flex;gap:.4rem;justify-content:center;flex-wrap:wrap;margin-bottom:1.25rem}
.fmt-badge{font-size:.7rem;font-weight:600;padding:2px 8px;border-radius:99px;border:1px solid}
.fmt-pdf{background:rgba(255,77,109,.1);color:#ff8fa3;border-color:rgba(255,77,109,.3)}
.fmt-doc{background:rgba(124,106,255,.1);color:#a78bfa;border-color:rgba(124,106,255,.3)}
.fmt-xls{background:rgba(0,212,170,.1);color:var(--accent);border-color:rgba(0,212,170,.3)}
.fmt-img{background:rgba(240,165,0,.1);color:var(--warn);border-color:rgba(240,165,0,.3)}
.fmt-txt{background:rgba(148,163,184,.1);color:#94a3b8;border-color:rgba(148,163,184,.3)}
.btn-browse{padding:.5rem 1.25rem;background:rgba(0,212,170,.12);border:1px solid rgba(0,212,170,.3);border-radius:8px;color:var(--accent);font-size:.8rem;cursor:pointer;transition:all .15s;font-weight:500}
.btn-browse:hover{background:rgba(0,212,170,.2)}
#file-input{display:none}

/* File loaded bar */
.file-bar{display:none;align-items:center;gap:.75rem;padding:.875rem 1rem;background:var(--card2);border:1px solid var(--border2);border-radius:var(--radius)}
.file-thumb{width:40px;height:40px;border-radius:8px;display:flex;align-items:center;justify-content:center;font-size:1.4rem;flex-shrink:0}
.ft-pdf{background:rgba(255,77,109,.1)}.ft-docx{background:rgba(124,106,255,.1)}
.ft-xlsx{background:rgba(0,212,170,.1)}.ft-pptx{background:rgba(240,165,0,.1)}.ft-other{background:rgba(148,163,184,.1)}
.file-info{flex:1;min-width:0}
.file-name{font-size:.875rem;font-weight:500;color:var(--text);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.file-meta{font-size:.75rem;color:var(--muted);margin-top:2px}
.btn-clear{background:none;border:none;color:var(--muted);cursor:pointer;font-size:1.1rem;padding:.2rem;border-radius:4px;transition:color .15s}
.btn-clear:hover{color:var(--danger)}

/* Operations */
.ops-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(130px,1fr));gap:.6rem}
.op-btn{padding:.65rem .75rem;border-radius:8px;border:1px solid var(--border2);background:var(--card2);cursor:pointer;transition:all .15s;display:flex;flex-direction:column;align-items:center;gap:.3rem;color:var(--muted);font-size:.75rem;font-weight:500}
.op-btn:hover{border-color:var(--border2);background:var(--card);color:var(--text)}
.op-btn.selected{border-color:var(--accent);background:rgba(0,212,170,.1);color:var(--accent)}
.op-btn .op-icon{font-size:1.3rem}

/* Extract button */
.btn-extract{width:100%;padding:.7rem;background:linear-gradient(135deg,var(--accent),#00b894);border:none;border-radius:8px;color:#001a14;font-size:.875rem;font-weight:700;cursor:pointer;transition:all .15s;letter-spacing:.03em}
.btn-extract:hover{opacity:.9;transform:translateY(-1px);box-shadow:0 4px 20px rgba(0,212,170,.3)}
.btn-extract:disabled{opacity:.4;cursor:default;transform:none;box-shadow:none}

/* Progress */
.progress-wrap{display:none;flex-direction:column;gap:.75rem}
.progress-track{height:3px;background:var(--border2);border-radius:99px;overflow:hidden}
.progress-fill{height:100%;background:linear-gradient(90deg,var(--accent),var(--accent2));border-radius:99px;transition:width .35s ease;width:0%}
.progress-msg{font-size:.8rem;color:var(--muted)}
.steps-row{display:flex;gap:.5rem;flex-wrap:wrap}
.step-pill{font-size:.7rem;padding:2px 10px;border-radius:99px;border:1px solid var(--border2);background:var(--card2);color:var(--muted);transition:all .25s}
.step-pill.active{border-color:var(--accent);color:var(--accent);background:rgba(0,212,170,.1)}
.step-pill.done{border-color:transparent;color:var(--accent);background:rgba(0,212,170,.05);opacity:.7}

/* Results */
.result-tabs{display:flex;gap:.25rem;padding:.75rem 1rem;border-bottom:1px solid var(--border);background:var(--card2);overflow-x:auto}
.r-tab{padding:.35rem .875rem;border-radius:6px;cursor:pointer;font-size:.78rem;font-weight:500;color:var(--muted);border:none;background:none;transition:all .15s;white-space:nowrap}
.r-tab:hover{color:var(--text);background:var(--card)}
.r-tab.active{color:var(--accent);background:rgba(0,212,170,.1)}
.tab-pane{display:none;padding:1.25rem}.tab-pane.active{display:block}

/* Stats */
.stat-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(120px,1fr));gap:.75rem}
.stat-box{background:var(--card2);border:1px solid var(--border);border-radius:10px;padding:.875rem;text-align:center}
.stat-val{font-size:1.5rem;font-weight:700;color:var(--accent)}
.stat-lbl{font-size:.7rem;color:var(--muted);margin-top:.25rem;text-transform:uppercase;letter-spacing:.05em}

/* Metadata table */
.meta-table{width:100%;border-collapse:collapse}
.meta-table tr{border-bottom:1px solid var(--border)}
.meta-table td{padding:.5rem .75rem;font-size:.82rem}
.meta-table td:first-child{color:var(--muted);width:35%;white-space:nowrap}
.meta-table td:last-child{color:var(--text);word-break:break-word}

/* Keywords */
.kw-cloud{display:flex;flex-wrap:wrap;gap:.5rem;padding:.5rem 0}
.kw-tag{padding:.25rem .75rem;border-radius:99px;font-size:.75rem;cursor:default;transition:transform .1s;background:rgba(0,212,170,.08);border:1px solid rgba(0,212,170,.2);color:var(--accent)}
.kw-tag:hover{transform:scale(1.05)}

/* Content blocks */
.page-block{border:1px solid var(--border);border-radius:8px;padding:1rem;margin-bottom:.75rem}
.page-num{font-size:.7rem;font-weight:700;color:var(--accent);text-transform:uppercase;letter-spacing:.08em;margin-bottom:.5rem}
.page-text{font-size:.82rem;line-height:1.8;color:var(--text);white-space:pre-wrap;word-break:break-word;max-height:300px;overflow-y:auto}
.heading-block{font-size:.95rem;font-weight:600;color:var(--accent);margin:1rem 0 .25rem}
.para-block{font-size:.82rem;line-height:1.75;margin-bottom:.4rem;color:var(--text)}
.slide-card{border:1px solid var(--border);border-radius:10px;padding:1rem;margin-bottom:.75rem;background:var(--card2)}
.slide-num{font-size:.65rem;font-weight:700;text-transform:uppercase;letter-spacing:.1em;color:var(--muted)}
.slide-title{font-size:.95rem;font-weight:600;color:var(--accent);margin:.25rem 0 .5rem}
.slide-bullet{font-size:.82rem;color:var(--text);padding:.15rem 0 .15rem .75rem;border-left:2px solid var(--border2)}
.slide-notes{font-size:.75rem;color:var(--muted);margin-top:.5rem;font-style:italic}

/* Table */
.tbl-wrap{overflow-x:auto;border-radius:8px;border:1px solid var(--border)}
.data-table{width:100%;border-collapse:collapse;font-size:.78rem;min-width:400px}
.data-table th{background:var(--card2);color:var(--muted);padding:.5rem .75rem;text-align:left;border-bottom:1px solid var(--border);font-weight:600;white-space:nowrap}
.data-table td{padding:.4rem .75rem;border-bottom:1px solid var(--border);color:var(--text);max-width:200px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.data-table tr:hover td{background:var(--card2)}

/* Search */
.search-bar{display:flex;gap:.5rem;margin-bottom:1rem}
.search-bar input{flex:1;background:var(--card2);border:1px solid var(--border2);border-radius:8px;padding:.5rem .875rem;color:var(--text);font-size:.82rem;outline:none}
.search-bar input:focus{border-color:var(--accent)}
.search-bar input::placeholder{color:var(--muted)}
.search-count{font-size:.75rem;color:var(--muted);align-self:center;white-space:nowrap}
mark{background:rgba(0,212,170,.25);color:var(--accent);border-radius:2px}

/* OCR / image */
.ocr-preview{display:grid;grid-template-columns:1fr 1fr;gap:1rem}
.ocr-img img{width:100%;border-radius:8px;border:1px solid var(--border)}
.ocr-text-box{font-size:.8rem;line-height:1.8;color:var(--text);white-space:pre-wrap;background:var(--card2);border:1px solid var(--border);border-radius:8px;padding:1rem;overflow-y:auto;max-height:400px}

/* Export panel */
.export-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(140px,1fr));gap:.6rem}
.exp-btn{padding:.75rem 1rem;border-radius:10px;border:1px solid var(--border2);background:var(--card2);cursor:pointer;transition:all .15s;display:flex;flex-direction:column;align-items:center;gap:.4rem;font-size:.78rem;font-weight:500;color:var(--text)}
.exp-btn:hover{border-color:var(--accent);background:rgba(0,212,170,.06);color:var(--accent)}
.exp-btn .ei{font-size:1.6rem}
.exp-btn .et{font-size:.65rem;color:var(--muted)}

/* History panel */
.hist-list{display:flex;flex-direction:column;gap:.4rem}
.hist-item{display:flex;align-items:center;gap:.75rem;padding:.6rem .875rem;border-radius:8px;cursor:pointer;border:1px solid transparent;transition:all .15s}
.hist-item:hover{background:var(--card2);border-color:var(--border)}
.hist-icon{width:32px;height:32px;border-radius:6px;display:flex;align-items:center;justify-content:center;font-size:1rem;flex-shrink:0}
.hist-name{font-size:.8rem;font-weight:500;color:var(--text);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;flex:1}
.hist-date{font-size:.7rem;color:var(--muted);flex-shrink:0}

/* Notification toast */
.toast{position:fixed;bottom:1.5rem;right:1.5rem;background:var(--card2);border:1px solid var(--border2);border-radius:10px;padding:.75rem 1.25rem;font-size:.8rem;color:var(--text);z-index:9999;transform:translateY(20px);opacity:0;transition:all .25s;pointer-events:none;max-width:280px}
.toast.show{transform:translateY(0);opacity:1}
.toast.success{border-color:rgba(0,212,170,.4);color:var(--accent)}
.toast.error{border-color:rgba(255,77,109,.4);color:#ff8fa3}

/* Empty state */
.empty{text-align:center;padding:3rem 1rem;color:var(--muted)}
.empty-icon{font-size:3rem;display:block;margin-bottom:.75rem;opacity:.4}

/* Util */
.flex-row{display:flex;align-items:center;gap:.5rem}
.badge{font-size:.65rem;font-weight:700;padding:2px 8px;border-radius:99px}
.badge-accent{background:rgba(0,212,170,.12);color:var(--accent)}
.badge-muted{background:var(--card2);color:var(--muted)}
.txt-muted{color:var(--muted)}
.txt-accent{color:var(--accent)}
.btn-sm{padding:.3rem .75rem;border-radius:6px;border:1px solid var(--border2);background:var(--card2);color:var(--muted);font-size:.72rem;cursor:pointer;transition:all .15s}
.btn-sm:hover{border-color:var(--accent);color:var(--accent)}

@media(max-width:700px){.shell{grid-template-columns:1fr;grid-template-rows:56px auto 1fr}
  .sidebar{display:none}.ocr-preview{grid-template-columns:1fr}}
</style>
</head>
<body>
<div class="shell">

  <!-- Top Bar -->
  <div class="topbar">
    <div class="logo">
      <div class="logo-icon">⚡</div>
      DocuMind
    </div>
    <span class="badge badge-muted">Document Intelligence</span>
    <div class="topbar-right">
      <div class="badge-dot"></div>
      <span class="txt-muted" style="font-size:.75rem">Ready</span>
    </div>
  </div>

  <!-- Sidebar -->
  <div class="sidebar">
    <div class="sidebar-section">Workspace</div>
    <button class="nav-item active" onclick="showPage('extract')" id="nav-extract">
      <span class="ni">📤</span> Extract Document
    </button>
    <button class="nav-item" onclick="showPage('results')" id="nav-results">
      <span class="ni">📊</span> Results
    </button>
    <button class="nav-item" onclick="showPage('export')" id="nav-export">
      <span class="ni">💾</span> Export & Save
    </button>
    <div class="nav-divider"></div>
    <div class="sidebar-section">Tools</div>
    <button class="nav-item" onclick="showPage('history')" id="nav-history">
      <span class="ni">🕒</span> File History
    </button>
    <button class="nav-item" onclick="showPage('search')" id="nav-search">
      <span class="ni">🔍</span> Search Content
    </button>
    <div class="nav-divider"></div>
    <div class="sidebar-section">Info</div>
    <button class="nav-item" onclick="showPage('about')" id="nav-about">
      <span class="ni">ℹ</span> About
    </button>
  </div>

  <!-- Main -->
  <div class="main" id="main-area">

    <!-- ═══ EXTRACT PAGE ═══ -->
    <div id="page-extract">

      <!-- Drop Zone -->
      <div class="card">
        <div class="card-header"><span>📂</span><span class="card-title">Load Document</span></div>
        <div class="card-body" style="display:flex;flex-direction:column;gap:1rem">
          <div class="drop-zone" id="drop-zone">
            <span class="dz-icon" id="dz-icon">📁</span>
            <div class="dz-title">Drop your file here</div>
            <div class="dz-sub">or click to browse from your computer</div>
            <div class="dz-formats">
              <span class="fmt-badge fmt-pdf">PDF</span>
              <span class="fmt-badge fmt-doc">DOCX · DOC</span>
              <span class="fmt-badge fmt-xls">XLSX · CSV</span>
              <span class="fmt-badge fmt-img">PPTX · PPT</span>
              <span class="fmt-badge fmt-img">JPG · PNG</span>
              <span class="fmt-badge fmt-txt">TXT · JSON · MD</span>
            </div>
            <button class="btn-browse" onclick="document.getElementById('file-input').click()">Browse Files</button>
            <input type="file" id="file-input" accept=".pdf,.docx,.doc,.xlsx,.xlsm,.xls,.pptx,.ppt,.csv,.tsv,.json,.jsonl,.txt,.log,.md,.html,.htm,.xml,.jpg,.jpeg,.png,.gif,.webp,.bmp,.tiff,.tif">
          </div>

          <div class="file-bar" id="file-bar">
            <div class="file-thumb" id="file-thumb"></div>
            <div class="file-info">
              <div class="file-name" id="file-name"></div>
              <div class="file-meta" id="file-meta"></div>
            </div>
            <button class="btn-clear" onclick="clearFile()" title="Remove file">✕</button>
          </div>
        </div>
      </div>

      <!-- Operations -->
      <div class="card">
        <div class="card-header"><span>⚙️</span><span class="card-title">Choose Operations</span><span class="badge badge-muted" style="margin-left:auto" id="ops-count">0 selected</span></div>
        <div class="card-body" style="display:flex;flex-direction:column;gap:1rem">
          <div class="ops-grid">
            <div class="op-btn selected" data-op="metadata" onclick="toggleOp(this)"><span class="op-icon">📋</span>Metadata</div>
            <div class="op-btn selected" data-op="text" onclick="toggleOp(this)"><span class="op-icon">📝</span>Extract Text</div>
            <div class="op-btn selected" data-op="tables" onclick="toggleOp(this)"><span class="op-icon">📊</span>Tables & Data</div>
            <div class="op-btn selected" data-op="keywords" onclick="toggleOp(this)"><span class="op-icon">🔑</span>Keywords</div>
            <div class="op-btn selected" data-op="stats" onclick="toggleOp(this)"><span class="op-icon">📈</span>Statistics</div>
            <div class="op-btn" data-op="ocr" onclick="toggleOp(this)"><span class="op-icon">🔤</span>OCR / Images</div>
            <div class="op-btn" data-op="structure" onclick="toggleOp(this)"><span class="op-icon">🗂</span>Structure</div>
            <div class="op-btn" data-op="summary" onclick="toggleOp(this)"><span class="op-icon">💡</span>AI Summary</div>
          </div>
          <button class="btn-extract" id="btn-extract" onclick="doExtract()" disabled>
            ⚡ Extract Document
          </button>
        </div>
      </div>

      <!-- Progress -->
      <div class="card" id="progress-card" style="display:none">
        <div class="card-header"><span>⏳</span><span class="card-title">Processing</span><span id="pct-label" class="badge badge-accent" style="margin-left:auto">0%</span></div>
        <div class="card-body" style="display:flex;flex-direction:column;gap:.875rem">
          <div class="progress-track"><div class="progress-fill" id="progress-fill"></div></div>
          <div class="progress-msg" id="progress-msg">Initializing…</div>
          <div class="steps-row">
            <span class="step-pill" id="step-start">Initialize</span>
            <span class="step-pill" id="step-parse">Parse</span>
            <span class="step-pill" id="step-extract">Extract</span>
            <span class="step-pill" id="step-ocr">OCR</span>
            <span class="step-pill" id="step-keywords">Keywords</span>
            <span class="step-pill" id="step-done">Complete</span>
          </div>
        </div>
      </div>

    </div><!-- /extract -->


    <!-- ═══ RESULTS PAGE ═══ -->
    <div id="page-results" style="display:none">
      <div class="card" id="results-card">
        <div class="card-header">
          <span>📊</span><span class="card-title" id="result-fname">Results</span>
          <span class="badge badge-accent" id="result-type" style="margin-left:auto"></span>
        </div>
        <div class="result-tabs" id="result-tabs"></div>
        <div id="result-body">
          <div class="empty"><span class="empty-icon">📂</span>No document extracted yet.<br>Go to <b>Extract Document</b> to get started.</div>
        </div>
      </div>
    </div>


    <!-- ═══ EXPORT PAGE ═══ -->
    <div id="page-export" style="display:none">
      <div class="card">
        <div class="card-header"><span>💾</span><span class="card-title">Export Extracted Data</span></div>
        <div class="card-body" style="display:flex;flex-direction:column;gap:1rem">
          <div style="font-size:.82rem;color:var(--muted)">Choose a format to download the extracted data from the last processed document.</div>
          <div class="export-grid">
            <button class="exp-btn" onclick="doExport('md')">
              <span class="ei">📝</span>Markdown<span class="et">.md — formatted</span>
            </button>
            <button class="exp-btn" onclick="doExport('json')">
              <span class="ei">⚙️</span>JSON<span class="et">.json — raw data</span>
            </button>
            <button class="exp-btn" onclick="doExport('txt')">
              <span class="ei">📄</span>Plain Text<span class="et">.txt — clean text</span>
            </button>
            <button class="exp-btn" onclick="doExport('html')">
              <span class="ei">🌐</span>HTML Report<span class="et">.html — visual</span>
            </button>
          </div>
          <div id="export-status" style="font-size:.78rem;color:var(--muted)"></div>
        </div>
      </div>
    </div>


    <!-- ═══ HISTORY PAGE ═══ -->
    <div id="page-history" style="display:none">
      <div class="card">
        <div class="card-header">
          <span>🕒</span><span class="card-title">File History</span>
          <button class="btn-sm" style="margin-left:auto" onclick="clearHistory()">Clear All</button>
        </div>
        <div class="card-body">
          <div class="hist-list" id="hist-list">
            <div class="empty"><span class="empty-icon">🕒</span>No history yet.</div>
          </div>
        </div>
      </div>
    </div>


    <!-- ═══ SEARCH PAGE ═══ -->
    <div id="page-search" style="display:none">
      <div class="card">
        <div class="card-header"><span>🔍</span><span class="card-title">Search Within Content</span></div>
        <div class="card-body">
          <div class="search-bar">
            <input type="text" id="search-input" placeholder="Search extracted text…" oninput="doSearch()">
            <span class="search-count" id="search-count"></span>
          </div>
          <div id="search-results"></div>
        </div>
      </div>
    </div>


    <!-- ═══ ABOUT PAGE ═══ -->
    <div id="page-about" style="display:none">
      <div class="card">
        <div class="card-header"><span>⚡</span><span class="card-title">About DocuMind</span></div>
        <div class="card-body" style="display:flex;flex-direction:column;gap:.875rem;font-size:.85rem;line-height:1.75;color:var(--muted)">
          <div style="font-size:1.5rem;font-weight:700;color:var(--accent)">DocuMind v2.0</div>
          <div>Ultra-advanced document intelligence platform. Extract, analyze, and export data from any document format — 100% offline, 100% free.</div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:.5rem;margin:.5rem 0">
            <div class="stat-box"><div class="stat-val">15+</div><div class="stat-lbl">File Formats</div></div>
            <div class="stat-box"><div class="stat-val">4</div><div class="stat-lbl">Export Formats</div></div>
            <div class="stat-box"><div class="stat-val">100%</div><div class="stat-lbl">Offline</div></div>
            <div class="stat-box"><div class="stat-val">Free</div><div class="stat-lbl">Forever</div></div>
          </div>
          <div><b style="color:var(--text)">Supported formats:</b> PDF, DOCX, DOC, XLSX, XLS, PPTX, PPT, CSV, TSV, JSON, JSONL, TXT, LOG, MD, HTML, XML, JPG, PNG, GIF, WEBP, BMP, TIFF</div>
          <div><b style="color:var(--text)">Powered by:</b> Python · Flask · pypdf · python-docx · openpyxl · python-pptx · pandas · Tesseract OCR · chardet</div>
        </div>
      </div>
    </div>

  </div><!-- /main -->
</div><!-- /shell -->

<div class="toast" id="toast"></div>

<script>
const socket = io();
let currentSid = null;
let currentResult = null;
let currentFile = null;
let selectedOps = new Set(['metadata','text','tables','keywords','stats']);

// ── Socket events ────────────────────────────────────────────────────────────
socket.on('connect', () => { currentSid = socket.id; });
socket.on('progress', d => updateProgress(d));
socket.on('result', d => { if(d.ok) handleResult(d.data); });
socket.on('error', d => { showToast('Error: '+d.msg,'error'); hideProgress(); });

// ── Pages ────────────────────────────────────────────────────────────────────
function showPage(name){
  document.querySelectorAll('[id^="page-"]').forEach(p=>p.style.display='none');
  document.querySelectorAll('.nav-item').forEach(n=>n.classList.remove('active'));
  document.getElementById('page-'+name).style.display='block';
  document.getElementById('nav-'+name)?.classList.add('active');
  if(name==='history') loadHistory();
}

// ── Drag & Drop ──────────────────────────────────────────────────────────────
const dz = document.getElementById('drop-zone');
dz.addEventListener('dragover', e=>{ e.preventDefault(); dz.classList.add('drag-over'); });
dz.addEventListener('dragleave', ()=>dz.classList.remove('drag-over'));
dz.addEventListener('drop', e=>{ e.preventDefault(); dz.classList.remove('drag-over'); const f=e.dataTransfer.files[0]; if(f) setFile(f); });
dz.addEventListener('click', e=>{ if(e.target===dz||e.target.id==='dz-icon') document.getElementById('file-input').click(); });
document.getElementById('file-input').addEventListener('change', e=>{ if(e.target.files[0]) setFile(e.target.files[0]); });

const extIcons = {pdf:'📄',docx:'📝',doc:'📝',xlsx:'📊',xls:'📊',xlsm:'📊',
  pptx:'📋',ppt:'📋',csv:'📋',tsv:'📋',json:'⚙️',jsonl:'⚙️',
  txt:'📃',log:'📃',md:'📃',html:'🌐',htm:'🌐',xml:'🌐',
  jpg:'🖼',jpeg:'🖼',png:'🖼',gif:'🖼',webp:'🖼',bmp:'🖼',tiff:'🖼',tif:'🖼'};
const extClass = {pdf:'ft-pdf',docx:'ft-docx',doc:'ft-docx',xlsx:'ft-xlsx',xls:'ft-xlsx',
  pptx:'ft-pptx',ppt:'ft-pptx',jpg:'ft-pptx',jpeg:'ft-pptx',png:'ft-pptx'};

function setFile(f){
  currentFile = f;
  const ext = f.name.split('.').pop().toLowerCase();
  document.getElementById('file-bar').style.display='flex';
  document.getElementById('file-thumb').textContent = extIcons[ext]||'📁';
  document.getElementById('file-thumb').className = 'file-thumb '+(extClass[ext]||'ft-other');
  document.getElementById('file-name').textContent = f.name;
  const kb = f.size>1048576 ? (f.size/1048576).toFixed(1)+' MB' : Math.round(f.size/1024)+' KB';
  document.getElementById('file-meta').textContent = kb+' · '+ext.toUpperCase();
  document.getElementById('btn-extract').disabled = false;
  document.getElementById('dz-icon').textContent = extIcons[ext]||'📁';
}

function clearFile(){
  currentFile = null;
  document.getElementById('file-bar').style.display='none';
  document.getElementById('file-input').value='';
  document.getElementById('btn-extract').disabled=true;
  document.getElementById('dz-icon').textContent='📁';
  document.getElementById('progress-card').style.display='none';
}

// ── Operations ────────────────────────────────────────────────────────────────
function toggleOp(el){
  const op = el.dataset.op;
  if(selectedOps.has(op)){ selectedOps.delete(op); el.classList.remove('selected'); }
  else { selectedOps.add(op); el.classList.add('selected'); }
  document.getElementById('ops-count').textContent = selectedOps.size+' selected';
}
document.getElementById('ops-count').textContent = selectedOps.size+' selected';

// ── Extract ───────────────────────────────────────────────────────────────────
async function doExtract(){
  if(!currentFile){ showToast('Please load a file first','error'); return; }
  document.getElementById('btn-extract').disabled=true;
  document.getElementById('progress-card').style.display='block';
  resetProgress();

  const fd = new FormData(); fd.append('file', currentFile);
  try{
    const resp = await fetch('/api/upload',{method:'POST',body:fd});
    const data = await resp.json();
    if(!data.ok){ showToast(data.error||'Upload failed','error'); document.getElementById('btn-extract').disabled=false; return; }
    socket.emit('extract',{file:data.name, operations:[...selectedOps], sid:currentSid});
  }catch(e){ showToast('Upload error: '+e.message,'error'); document.getElementById('btn-extract').disabled=false; }
}

// ── Progress ──────────────────────────────────────────────────────────────────
const stepMap = {start:'step-start',parse:'step-parse',extract:'step-extract',
  ocr:'step-ocr',keywords:'step-keywords',done:'step-done'};
let lastStep = null;

function resetProgress(){
  document.getElementById('progress-fill').style.width='0%';
  document.getElementById('pct-label').textContent='0%';
  document.getElementById('progress-msg').textContent='Initializing…';
  Object.values(stepMap).forEach(id=>{ const el=document.getElementById(id); el.className='step-pill'; });
  lastStep = null;
}

function updateProgress(d){
  document.getElementById('progress-fill').style.width=d.pct+'%';
  document.getElementById('pct-label').textContent=d.pct+'%';
  document.getElementById('progress-msg').textContent=d.msg||'';
  if(d.step){
    if(lastStep && lastStep!==d.step){
      const prev=document.getElementById(stepMap[lastStep]); if(prev) prev.className='step-pill done';
    }
    const cur=document.getElementById(stepMap[d.step]||'step-start'); if(cur) cur.className='step-pill active';
    lastStep=d.step;
  }
}

function hideProgress(){ document.getElementById('progress-card').style.display='none'; }

// ── Results ───────────────────────────────────────────────────────────────────
function handleResult(data){
  currentResult = data;
  updateProgress({pct:100,msg:'Extraction complete!',step:'done'});
  setTimeout(()=>{
    document.getElementById('btn-extract').disabled=false;
    hideProgress();
    buildResults(data);
    showPage('results');
    showToast('Extraction complete!','success');
  },600);
}

function buildResults(data){
  const dt   = data.type||'?';
  const fname= data.filename||'Document';
  document.getElementById('result-fname').textContent=fname;
  document.getElementById('result-type').textContent=dt;

  const tabs=[{id:'overview',label:'📊 Overview'},{id:'content',label:'📄 Content'},
    {id:'keywords',label:'🔑 Keywords'},{id:'raw',label:'⚙️ Raw JSON'}];
  if(data.tables&&data.tables.length) tabs.splice(2,0,{id:'tables',label:'📋 Tables'});
  if(dt==='IMAGE') tabs.splice(1,0,{id:'ocr',label:'🔤 OCR'});

  const tabBar = document.getElementById('result-tabs');
  tabBar.innerHTML = tabs.map((t,i)=>`<button class="r-tab${i===0?' active':''}" onclick="switchTab('${t.id}',this)">${t.label}</button>`).join('');

  const body = document.getElementById('result-body');
  body.innerHTML = tabs.map((t,i)=>`<div class="tab-pane${i===0?' active':''}" id="tab-${t.id}">${buildTab(t.id,data)}</div>`).join('');
}

function switchTab(id,el){
  document.querySelectorAll('.r-tab').forEach(t=>t.classList.remove('active'));
  document.querySelectorAll('.tab-pane').forEach(p=>p.classList.remove('active'));
  el.classList.add('active');
  document.getElementById('tab-'+id).classList.add('active');
}

function buildTab(id, data){
  const dt = data.type||'';
  if(id==='overview') return buildOverview(data);
  if(id==='keywords') return buildKeywords(data);
  if(id==='raw')      return buildRaw(data);
  if(id==='tables')   return buildTables(data);
  if(id==='ocr')      return buildOCR(data);
  if(id==='content')  return buildContent(data);
  return '<div class="empty">No data</div>';
}

function buildOverview(data){
  const stats = data.stats||{};
  const meta  = data.metadata||{};
  const statsHtml = Object.entries(stats).length
    ? `<div class="stat-grid">${Object.entries(stats).map(([k,v])=>`<div class="stat-box"><div class="stat-val">${v}</div><div class="stat-lbl">${k}</div></div>`).join('')}</div>`
    : '<div class="txt-muted">No statistics available.</div>';
  const metaHtml = Object.entries(meta).filter(([k,v])=>v&&v!='').length
    ? `<table class="meta-table">${Object.entries(meta).filter(([k,v])=>v&&v!='').map(([k,v])=>`<tr><td>${k}</td><td>${escH(String(v).slice(0,300))}</td></tr>`).join('')}</table>`
    : '<div class="txt-muted">No metadata available.</div>';
  return `<h3 style="font-size:.78rem;text-transform:uppercase;letter-spacing:.08em;color:var(--muted);margin-bottom:.75rem">Statistics</h3>${statsHtml}
    <h3 style="font-size:.78rem;text-transform:uppercase;letter-spacing:.08em;color:var(--muted);margin:.875rem 0 .75rem">Metadata</h3>${metaHtml}`;
}

function buildKeywords(data){
  const kws = data.keywords||[];
  if(!kws.length) return '<div class="empty"><span class="empty-icon">🔑</span>No keywords extracted.</div>';
  const max = kws[0]?.count||1;
  return `<div class="kw-cloud">${kws.map(k=>{
    const sz = 11+Math.round(7*(k.count/max));
    return `<span class="kw-tag" style="font-size:${sz}px" title="${k.count} occurrences">${escH(k.word)}</span>`;
  }).join('')}</div>`;
}

function buildContent(data){
  const dt = data.type||'';
  if(dt==='PDF'){
    const pages = data.pages||[];
    if(!pages.length) return '<div class="empty">No pages found.</div>';
    return pages.map(p=>p.text?`<div class="page-block"><div class="page-num">Page ${p.page} · ${p.words} words</div><div class="page-text">${escH(p.text.slice(0,2000))}</div></div>`:'').join('');
  }
  if(dt==='DOCX'){
    const parts = data.paragraphs||[];
    return parts.slice(0,200).map(p=>{
      if(p.style&&p.style.includes('Heading')) return `<div class="heading-block">${escH(p.text)}</div>`;
      return `<div class="para-block">${escH(p.text.slice(0,500))}</div>`;
    }).join('');
  }
  if(dt==='PPTX'){
    return (data.slides||[]).map(s=>`
      <div class="slide-card">
        <div class="slide-num">Slide ${s.slide} · ${s.words} words</div>
        <div class="slide-title">${escH(s.title)}</div>
        ${s.text.slice(1).map(t=>`<div class="slide-bullet">• ${escH(t.slice(0,300))}</div>`).join('')}
        ${s.notes?`<div class="slide-notes">📝 Notes: ${escH(s.notes.slice(0,200))}</div>`:''}
      </div>`).join('');
  }
  if(dt==='XLSX'){ return buildSheets(data); }
  if(dt==='CSV'){
    return buildDataTable(data.columns||[], data.preview||[]);
  }
  if(dt==='JSON'||dt==='JSONL'){
    const txt = JSON.stringify(data.content||{}, null, 2).slice(0,5000);
    return `<pre style="font-size:.78rem;color:var(--text);white-space:pre-wrap;font-family:monospace;line-height:1.6">${escH(txt)}</pre>`;
  }
  const txt = data.content||data.ocr_text||data.text||'';
  return `<pre style="font-size:.82rem;line-height:1.8;color:var(--text);white-space:pre-wrap;word-break:break-word">${escH(txt.slice(0,8000))}</pre>`;
}

function buildSheets(data){
  if(!(data.sheets||[]).length) return '<div class="empty">No sheets found.</div>';
  return data.sheets.map(sh=>`
    <h3 style="font-size:.82rem;font-weight:600;color:var(--accent);margin-bottom:.6rem">📊 ${escH(sh.name)} (${sh.rows} rows)</h3>
    ${buildDataTable(sh.columns, sh.preview)}
    <div style="margin-bottom:1.25rem"></div>`).join('');
}

function buildDataTable(cols, rows){
  if(!cols.length) return '<div class="txt-muted">No data</div>';
  const th = cols.map(c=>`<th>${escH(String(c))}</th>`).join('');
  const tr = rows.slice(0,50).map(row=>`<tr>${cols.map(c=>`<td>${escH(String(row[c]??'').slice(0,80))}</td>`).join('')}</tr>`).join('');
  return `<div class="tbl-wrap"><table class="data-table"><thead><tr>${th}</tr></thead><tbody>${tr}</tbody></table></div>`;
}

function buildTables(data){
  const tbls = data.tables||[];
  if(!tbls.length) return '<div class="empty"><span class="empty-icon">📋</span>No tables found.</div>';
  return tbls.map((tbl,i)=>{
    if(Array.isArray(tbl)&&tbl.length){
      const headers=tbl[0];
      const th=headers.map(h=>`<th>${escH(String(h))}</th>`).join('');
      const tr=tbl.slice(1).map(row=>`<tr>${row.map(c=>`<td>${escH(String(c).slice(0,100))}</td>`).join('')}</tr>`).join('');
      return `<h3 style="font-size:.8rem;color:var(--muted);margin-bottom:.5rem">Table ${i+1}</h3><div class="tbl-wrap" style="margin-bottom:1rem"><table class="data-table"><thead><tr>${th}</tr></thead><tbody>${tr}</tbody></table></div>`;
    }
    if(tbl.data&&tbl.data.length){
      const rows=tbl.data; const headers=rows[0];
      const th=headers.map(h=>`<th>${escH(String(h||''))}</th>`).join('');
      const tr=rows.slice(1).map(row=>`<tr>${(row||[]).map(c=>`<td>${escH(String(c||'').slice(0,100))}</td>`).join('')}</tr>`).join('');
      return `<h3 style="font-size:.8rem;color:var(--muted);margin-bottom:.5rem">Table ${i+1} ${tbl.page?'(Page '+tbl.page+')':''}</h3><div class="tbl-wrap" style="margin-bottom:1rem"><table class="data-table"><thead><tr>${th}</tr></thead><tbody>${tr}</tbody></table></div>`;
    }
    return '';
  }).join('');
}

function buildOCR(data){
  const thumb = data.thumbnail||'';
  const text  = data.ocr_text||'';
  return `<div class="ocr-preview">
    ${thumb?`<div class="ocr-img"><img src="${thumb}" alt="Document preview"></div>`:'<div class="txt-muted" style="text-align:center;padding:2rem">No preview</div>'}
    <div class="ocr-text-box">${text?escH(text):'<span style="color:var(--muted)">No text detected</span>'}</div>
  </div>`;
}

function buildRaw(data){
  const txt = JSON.stringify(data, null, 2).slice(0,20000);
  return `<div style="position:relative">
    <button class="btn-sm" style="position:absolute;top:0;right:0" onclick="copyJSON()">Copy JSON</button>
    <pre id="raw-json" style="font-size:.75rem;line-height:1.6;color:#94a3b8;font-family:monospace;white-space:pre-wrap;word-break:break-word;padding-top:2rem">${escH(txt)}</pre>
  </div>`;
}

function copyJSON(){
  navigator.clipboard.writeText(JSON.stringify(currentResult,null,2)).then(()=>showToast('JSON copied!','success'));
}

// ── Export ────────────────────────────────────────────────────────────────────
async function doExport(fmt){
  if(!currentResult){ showToast('No extraction data. Run an extraction first.','error'); return; }
  document.getElementById('export-status').textContent='Preparing download…';
  try{
    const resp = await fetch('/api/export',{method:'POST',headers:{'Content-Type':'application/json'},
      body:JSON.stringify({format:fmt,sid:currentSid})});
    if(!resp.ok){ const e=await resp.json(); throw new Error(e.error||'Export failed'); }
    const blob = await resp.blob();
    const url  = URL.createObjectURL(blob);
    const a    = document.createElement('a'); a.href=url;
    a.download = resp.headers.get('Content-Disposition')?.match(/filename="(.+)"/)?.[1] || 'export.'+fmt;
    a.click(); URL.revokeObjectURL(url);
    document.getElementById('export-status').textContent='Downloaded: '+a.download;
    showToast('File saved!','success');
  }catch(e){ showToast(e.message,'error'); document.getElementById('export-status').textContent=''; }
}

// ── History ───────────────────────────────────────────────────────────────────
async function loadHistory(){
  const resp = await fetch('/api/history'); const hist = await resp.json();
  const el   = document.getElementById('hist-list');
  if(!hist.length){ el.innerHTML='<div class="empty"><span class="empty-icon">🕒</span>No history yet.</div>'; return; }
  el.innerHTML = hist.map(h=>`
    <div class="hist-item">
      <div class="hist-icon" style="background:rgba(0,212,170,.1);color:var(--accent)">${extIcons[h.name.split('.').pop().toLowerCase()]||'📁'}</div>
      <div class="hist-name">${escH(h.name)}</div>
      <span class="badge badge-muted">${h.type||'?'}</span>
      <div class="hist-date">${h.date||''}</div>
    </div>`).join('');
}

async function clearHistory(){
  await fetch('/api/clear_history',{method:'POST'}); loadHistory(); showToast('History cleared');
}

// ── Search ────────────────────────────────────────────────────────────────────
function doSearch(){
  const q   = document.getElementById('search-input').value.trim().toLowerCase();
  const res = document.getElementById('search-results');
  const cnt = document.getElementById('search-count');
  if(!currentResult){ res.innerHTML='<div class="txt-muted">No document loaded yet.</div>'; return; }
  if(q.length<2){ res.innerHTML=''; cnt.textContent=''; return; }

  const dt   = currentResult.type||'';
  let chunks = [];
  if(dt==='PDF')  chunks=(currentResult.pages||[]).map(p=>({label:'Page '+p.page, text:p.text}));
  if(dt==='DOCX') chunks=(currentResult.paragraphs||[]).map((p,i)=>({label:'Para '+(i+1)+' ['+p.style+']', text:p.text}));
  if(dt==='PPTX') chunks=(currentResult.slides||[]).flatMap(s=>s.text.map((t,i)=>({label:'Slide '+s.slide+' line '+(i+1),text:t})));
  if(!chunks.length){ const txt=currentResult.content||currentResult.ocr_text||currentResult.text||''; chunks=txt.split('\n').map((t,i)=>({label:'Line '+(i+1),text:t})); }

  const hits = chunks.filter(c=>c.text.toLowerCase().includes(q));
  cnt.textContent = hits.length+' match'+(hits.length===1?'':'es');

  if(!hits.length){ res.innerHTML='<div class="txt-muted" style="padding:.5rem 0">No matches found.</div>'; return; }

  const re = new RegExp('('+q.replace(/[.*+?^${}()|[\]\\]/g,'\\$&')+')','gi');
  res.innerHTML = hits.slice(0,30).map(h=>`
    <div class="page-block" style="margin-bottom:.5rem">
      <div class="page-num">${escH(h.label)}</div>
      <div class="page-text" style="max-height:80px">${escH(h.text).replace(re,'<mark>$1</mark>')}</div>
    </div>`).join('');
}

// ── Util ──────────────────────────────────────────────────────────────────────
function escH(s){ const d=document.createElement('div'); d.textContent=s; return d.innerHTML; }

function showToast(msg, type=''){
  const t=document.getElementById('toast');
  t.textContent=msg; t.className='toast '+(type||'');
  setTimeout(()=>t.classList.add('show'),10);
  setTimeout(()=>t.classList.remove('show'),3000);
}
</script>
</body></html>"""

# ══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    import webbrowser
    port = 5050
    print(f"""
╔══════════════════════════════════════════════╗
║   ⚡  DocuMind — Document Intelligence       ║
║   Server running at http://localhost:{port}     ║
║   Press Ctrl+C to stop                      ║
╚══════════════════════════════════════════════╝
    """)
    threading.Timer(1.2, lambda: webbrowser.open(f"http://localhost:{port}")).start()
    socketio.run(app, host="0.0.0.0", port=port, debug=False, allow_unsafe_werkzeug=True)
