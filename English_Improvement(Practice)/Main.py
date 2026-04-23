#!/usr/bin/env python3
"""
╔══════════════════════════════════════════════════════════════╗
║     🇬🇧  ENGLISH IMPROVEMENT TOOL  — GUI Edition  🇬🇧        ║
║  Grammar · Vocabulary · Practice · History · Export (PDF/TXT)║
╚══════════════════════════════════════════════════════════════╝

Requirements:
    pip install customtkinter reportlab language-tool-python
    pip install transformers torch sentencepiece   (for AI corrections)
    pip install SpeechRecognition pyaudio          (optional, speech input)
"""

# ─────────────────────────────────────────────────────────────
#  ENV GUARDS — must come before any HuggingFace import
# ─────────────────────────────────────────────────────────────
import os, sys, re, json, random, difflib, datetime, warnings, logging
import threading, shutil, textwrap
from collections import Counter
from pathlib import Path
from typing import Optional

os.environ.update({
    "TRANSFORMERS_OFFLINE":          "1",
    "HF_DATASETS_OFFLINE":           "1",
    "HF_HUB_DISABLE_IMPLICIT_TOKEN": "1",
    "HF_HUB_DISABLE_TELEMETRY":      "1",
    "TRANSFORMERS_VERBOSITY":        "error",
})
warnings.filterwarnings("ignore")
logging.disable(logging.CRITICAL)

try:
    import transformers.safetensors_conversion as _sc
    _sc.auto_conversion = lambda *a, **k: None
except Exception:
    pass

# ─────────────────────────────────────────────────────────────
#  GUI IMPORTS
# ─────────────────────────────────────────────────────────────
import tkinter as tk
from tkinter import filedialog, messagebox
try:
    import customtkinter as ctk
    ctk.set_appearance_mode("dark")
    ctk.set_default_color_theme("blue")
    HAS_CTK = True
except ImportError:
    HAS_CTK = False
    print("⚠  customtkinter not found. Run:  pip install customtkinter")
    sys.exit(1)

# ─────────────────────────────────────────────────────────────
#  OPTIONAL DEPS
# ─────────────────────────────────────────────────────────────
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib import colors as rl_colors
    from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer,
                                    Table, TableStyle, HRFlowable)
    from reportlab.lib.units import cm
    HAS_PDF = True
except ImportError:
    HAS_PDF = False

try:
    import speech_recognition as sr
    HAS_SR = True
except ImportError:
    HAS_SR = False

try:
    import pyttsx3
    HAS_TTS = True
except ImportError:
    HAS_TTS = False

# ═════════════════════════════════════════════════════════════
#  COLOUR PALETTE
# ═════════════════════════════════════════════════════════════
PAL = {
    "bg":        "#0f1117",
    "sidebar":   "#161b27",
    "card":      "#1e2535",
    "card2":     "#252d3d",
    "accent":    "#4f8ef7",
    "accent2":   "#6c63ff",
    "green":     "#22c55e",
    "yellow":    "#f59e0b",
    "red":       "#ef4444",
    "cyan":      "#22d3ee",
    "purple":    "#a855f7",
    "text":      "#e2e8f0",
    "muted":     "#64748b",
    "border":    "#2d3748",
    "hover":     "#2a3347",
}

FONT_TITLE  = ("Segoe UI", 22, "bold")
FONT_HEAD   = ("Segoe UI", 14, "bold")
FONT_BODY   = ("Segoe UI", 11)
FONT_MONO   = ("Consolas", 11)
FONT_SMALL  = ("Segoe UI", 9)

# ═════════════════════════════════════════════════════════════
#  PROGRESS / PERSISTENCE
# ═════════════════════════════════════════════════════════════
MAX_HISTORY = 200

try:
    PROGRESS_FILE = Path(__file__).parent / "english_progress.json"
except NameError:
    PROGRESS_FILE = Path.home() / ".english_progress.json"

_DEFAULTS = {
    "sessions": 0, "sentences_checked": 0, "total_errors_detected": 0,
    "scores": [], "common_mistakes": [], "practice_attempts": 0,
    "practice_correct": 0, "history": [],
}

def load_progress() -> dict:
    if PROGRESS_FILE.exists():
        try:
            with open(PROGRESS_FILE, "r", encoding="utf-8") as f:
                return {**_DEFAULTS, **json.load(f)}
        except Exception:
            pass
    return dict(_DEFAULTS)

def save_progress(data: dict) -> None:
    data["history"]         = data["history"][-MAX_HISTORY:]
    data["common_mistakes"] = data["common_mistakes"][-200:]
    try:
        with open(PROGRESS_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
    except OSError:
        pass

progress = load_progress()
progress["sessions"] += 1

# ═════════════════════════════════════════════════════════════
#  LAZY-LOADED ML MODELS
# ═════════════════════════════════════════════════════════════
_tokenizer = _model = _tool = None
_tts_engine = None
_tts_lock   = threading.Lock()

def get_grammar_tool():
    global _tool
    if _tool is None:
        import language_tool_python
        _tool = language_tool_python.LanguageTool("en-US")
    return _tool

def get_ai_model():
    global _tokenizer, _model
    if _tokenizer is None:
        from transformers import AutoTokenizer, AutoModelForSeq2SeqLM
        MODEL = "prithivida/grammar_error_correcter_v1"
        _tokenizer = AutoTokenizer.from_pretrained(MODEL)
        _model     = AutoModelForSeq2SeqLM.from_pretrained(MODEL)
    return _tokenizer, _model

def ai_correct(text: str) -> str:
    try:
        tok, mdl = get_ai_model()
        inp = tok.encode("gec: " + text, return_tensors="pt",
                         truncation=True, max_length=256)
        out = mdl.generate(inp, max_length=256, num_beams=5,
                           early_stopping=True, no_repeat_ngram_size=2)
        return tok.decode(out[0], skip_special_tokens=True).strip()
    except Exception:
        return text          # fallback: return original if model unavailable

# ═════════════════════════════════════════════════════════════
#  NLP HELPERS  (same logic as CLI version)
# ═════════════════════════════════════════════════════════════
VOCAB_UPGRADES: dict[str, list[str]] = {
    "good":["excellent","outstanding","superb","commendable"],
    "bad":["poor","inadequate","unsatisfactory","detrimental"],
    "big":["substantial","considerable","enormous","significant"],
    "small":["minimal","minor","compact","negligible"],
    "very":["extremely","remarkably","exceptionally","considerably"],
    "nice":["pleasant","delightful","appealing","admirable"],
    "get":["obtain","acquire","receive","achieve"],
    "use":["utilise","employ","apply","leverage"],
    "show":["demonstrate","illustrate","reveal","exhibit"],
    "think":["believe","consider","contemplate","assume"],
    "make":["create","develop","establish","construct"],
    "say":["state","mention","declare","assert"],
    "help":["assist","support","aid","facilitate"],
    "need":["require","demand","necessitate"],
    "like":["appreciate","favour","admire","prefer"],
    "fast":["rapid","swift","prompt","efficient"],
    "slow":["gradual","deliberate","unhurried","measured"],
    "hard":["challenging","demanding","arduous","rigorous"],
    "easy":["straightforward","effortless","manageable","simple"],
    "important":["crucial","essential","vital","significant"],
    "many":["numerous","several","abundant","multiple"],
    "often":["frequently","regularly","consistently","commonly"],
    "also":["furthermore","additionally","moreover","besides"],
    "but":["however","nevertheless","nonetheless","yet"],
    "so":["therefore","consequently","thus","hence"],
    "start":["commence","initiate","begin","launch"],
    "end":["conclude","finalise","terminate","complete"],
    "happy":["pleased","delighted","content","thrilled"],
    "sad":["sorrowful","melancholy","disheartened","dejected"],
    "angry":["frustrated","irritated","indignant","displeased"],
    "problem":["challenge","obstacle","difficulty","issue"],
    "try":["attempt","endeavour","strive","aim"],
    "work":["function","operate","perform","execute"],
    "change":["modify","adjust","transform","revise"],
    "talk":["discuss","communicate","converse","address"],
    "give":["provide","offer","present","supply"],
    "find":["discover","identify","locate","determine"],
    "understand":["comprehend","grasp","perceive","recognise"],
    "explain":["clarify","elaborate","describe","illustrate"],
    "write":["compose","draft","author","document"],
    "speak":["communicate","express","articulate","convey"],
}

_PASSIVE_RE = re.compile(
    r"\b(is|are|was|were|be|been|being)\s+"
    r"(\w+ed|born|broken|built|bought|caught|chosen|done|drawn|"
    r"given|gone|grown|heard|held|hurt|kept|known|laid|left|lost|"
    r"made|met|paid|put|read|said|seen|sold|sent|shown|taken|"
    r"taught|told|thought|thrown|understood|won|written)\b",
    re.IGNORECASE,
)

def readability_level(text: str) -> tuple[str, str]:
    words  = text.split()
    wc     = max(len(words), 1)
    avg_wl = sum(len(w.strip(".,!?;:\"'()")) for w in words) / wc
    sents  = [s for s in re.split(r"[.!?]+", text) if s.strip()]
    avg_sl = wc / max(len(sents), 1)
    if avg_wl < 4.5 and avg_sl < 12:  return "Beginner",     PAL["green"]
    if avg_wl < 6.0 and avg_sl < 22:  return "Intermediate", PAL["yellow"]
    return "Advanced", PAL["cyan"]

def sentence_type(text: str) -> str:
    t = text.strip()
    if t.endswith("?"): return "❓ Interrogative"
    if t.endswith("!"): return "❕ Exclamatory"
    if re.match(r"^(do|does|did|is|are|was|were|have|has|had|can|could|"
                r"will|would|shall|should|may|might|must)\b", t, re.I):
        return "❓ Interrogative"
    if re.match(r"^(please|don'?t|do|go|stop|wait|tell|show|try|open|"
                r"close|come|sit|stand|listen)\b", t, re.I):
        return "📣 Imperative"
    return "📝 Declarative"

def count_syllables(w: str) -> int:
    w = w.lower().strip(".,!?;:'\"()")
    c = len(re.findall(r"[aeiou]+", w))
    if w.endswith("e") and c > 1: c -= 1
    return max(1, c)

def flesch_score(text: str) -> tuple[int, str]:
    words = re.findall(r"\b\w+\b", text)
    wc    = max(len(words), 1)
    sents = max(len(re.findall(r"[.!?]", text)), 1)
    syls  = sum(count_syllables(w) for w in words)
    raw   = 206.835 - 1.015*(wc/sents) - 84.6*(syls/wc)
    score = max(0, min(100, round(raw)))
    label = "Easy to read" if score>=70 else "Moderate" if score>=50 else "Complex/Academic"
    return score, label

def grammar_score(text: str, matches: list) -> tuple[int, str, str]:
    wc      = max(len(text.split()), 1)
    density = min(len(matches)/wc, 1.0)
    score   = max(0, round(100 - density*100))
    if score >= 90: return score, "A — Excellent",  PAL["green"]
    if score >= 75: return score, "B — Good",        PAL["cyan"]
    if score >= 50: return score, "C — Needs Work",  PAL["yellow"]
    return score, "D — Poor", PAL["red"]

def suggest_vocabulary(text: str) -> list[tuple[str, list[str]]]:
    words   = set(re.findall(r"\b[a-z]+\b", text.lower()))
    matches = words & VOCAB_UPGRADES.keys()
    return sorted((w, VOCAB_UPGRADES[w]) for w in matches)

# ═════════════════════════════════════════════════════════════
#  PRACTICE EXERCISES
# ═════════════════════════════════════════════════════════════
EXERCISES: dict[str, list[tuple[str, str, str]]] = {
    "Beginner": [
        ("She __ to school every day.", "goes",
         "Use 'goes' with third-person singular in simple present."),
        ("They __ playing football right now.", "are",
         "Use 'are' for plural subjects in present continuous."),
        ("I __ a letter yesterday.", "wrote",
         "Use simple past for completed actions."),
        ("The children enjoy __ in the park.", "playing",
         "After 'enjoy', use the gerund (-ing form)."),
        ("__ is no milk in the fridge.", "There",
         "'There is/are' states existence."),
    ],
    "Intermediate": [
        ("He __ not finished his homework yet.", "has",
         "Use 'has' with he/she/it in present perfect tense."),
        ("She is more intelligent __ her brother.", "than",
         "'Than' is used for comparisons, not 'then'."),
        ("__ you please help me with this?", "Could",
         "'Could you' is a polite request form."),
        ("The news __ surprising.", "is",
         "'News' is uncountable — use a singular verb."),
        ("I have lived here __ five years.", "for",
         "Use 'for' with a duration; 'since' with a point in time."),
    ],
    "Advanced": [
        ("Neither of the students __ ready.", "was",
         "Use singular verb with 'neither of the'."),
        ("If I __ rich, I would travel the world.", "were",
         "Use 'were' for all subjects in hypothetical/subjunctive mood."),
        ("She is looking forward __ meeting you.", "to",
         "'Look forward to' is followed by a gerund (-ing)."),
        ("Despite __ tired, she kept working.", "being",
         "After 'despite', use a gerund (verb + -ing)."),
        ("The committee __ decided to postpone.", "has",
         "Collective nouns take singular verbs in American English."),
        ("She made me __ the document again.", "rewrite",
         "After 'make someone', use the bare infinitive (no 'to')."),
        ("I am used to __ early in the morning.", "waking",
         "'Be used to' is followed by a gerund."),
    ],
}

WRITING_TIPS: list[tuple[str, str]] = [
    ("Avoid double negatives", "'I don't know nothing' → 'I don't know anything'"),
    ("Use articles correctly", "'I am student' → 'I am a student'. Always use a/an before singular nouns."),
    ("Subject-verb agreement", "'She go' → 'She goes'. Add -s/-es for he/she/it in present simple."),
    ("Tense consistency", "'She walked in and says hello' → 'She walked in and said hello.'"),
    ("Comma after introductory phrases", "'However she was late' → 'However, she was late.'"),
    ("Its vs It's", "'Its' = possessive. 'It's' = it is. Don't confuse them."),
    ("Parallel structure", "'She likes reading, writing, and to swim' → '…reading, writing, and swimming'"),
    ("Avoid redundancy", "'Past history' → 'history'. 'End result' → 'result'."),
    ("Active over passive", "'The book was read by him' → 'He read the book.'"),
    ("Affect vs Effect", "'Affect' = verb (to influence). 'Effect' = noun (the result)."),
    ("Fewer vs Less", "'Less mistakes' → 'Fewer mistakes'. Use 'fewer' for countable nouns."),
    ("Who vs Whom", "'Who' is a subject. 'Whom' is an object: 'To whom did you speak?'"),
    ("Then vs Than", "'Then' = time order. 'Than' = comparison. 'Better than', not 'better then'."),
    ("Could of / Should of — WRONG", "Always write 'could have', 'should have', 'would have' — never 'of'."),
    ("Overusing 'very'", "'very big' → 'enormous'. 'very tired' → 'exhausted'."),
    ("Vary sentence openers", "Don't always start with 'I'. Try 'Personally…', 'In my view…', 'Recently…'"),
]

# ═════════════════════════════════════════════════════════════
#  EXPORT HELPERS
# ═════════════════════════════════════════════════════════════
def export_to_txt(data: dict, filepath: str) -> None:
    lines = [
        "=" * 60,
        "   🇬🇧  ENGLISH IMPROVEMENT TOOL  —  Session Report",
        f"   Generated: {datetime.datetime.now().strftime('%Y-%m-%d  %H:%M')}",
        "=" * 60, "",
    ]
    if "original" in data:
        lines += [
            "── CHECK & IMPROVE ─────────────────────────────────",
            f"  Original  : {data.get('original','')}",
            f"  Corrected : {data.get('corrected','')}",
            f"  Score     : {data.get('score','')}/100",
            f"  Errors    : {data.get('errors',0)}",
            "",
        ]
        for i, e in enumerate(data.get("error_list", []), 1):
            lines.append(f"  Error {i}: {e.get('text','')}  — {e.get('message','')}")
            lines.append(f"    Rule: {e.get('rule','')}")
            if e.get("fixes"):
                lines.append(f"    Fix : {e.get('fixes','')}")
        lines.append("")
        if data.get("vocab"):
            lines.append("── VOCABULARY UPGRADES ──────────────────────────────")
            for word, alts in data["vocab"]:
                lines.append(f"  {word:16s} →  {' | '.join(alts[:3])}")
            lines.append("")

    hist = progress.get("history", [])
    if hist:
        lines += [
            "── HISTORY (last 20) ────────────────────────────────",
            f"  {'Date':<12}  {'Score':>6}  {'Errors':>6}  Sentence",
            "  " + "-" * 55,
        ]
        for e in reversed(hist[-20:]):
            snip = e["original"][:38] + ("…" if len(e["original"])>38 else "")
            lines.append(f"  {e['date']:<12}  {e['score']:>5}/100  {e['errors']:>6}  {snip}")

    with open(filepath, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def export_to_pdf(data: dict, filepath: str) -> None:
    if not HAS_PDF:
        raise RuntimeError("reportlab not installed. Run: pip install reportlab")

    doc  = SimpleDocTemplate(filepath, pagesize=A4,
                             topMargin=1.5*cm, bottomMargin=1.5*cm,
                             leftMargin=2*cm, rightMargin=2*cm)
    ss   = getSampleStyleSheet()
    body_style = ParagraphStyle("body", parent=ss["Normal"],
                                fontName="Helvetica", fontSize=10,
                                textColor=rl_colors.HexColor("#1e293b"),
                                spaceAfter=6)
    h1   = ParagraphStyle("h1", parent=ss["Heading1"],
                           fontName="Helvetica-Bold", fontSize=18,
                           textColor=rl_colors.HexColor("#1e40af"), spaceAfter=4)
    h2   = ParagraphStyle("h2", parent=ss["Heading2"],
                           fontName="Helvetica-Bold", fontSize=13,
                           textColor=rl_colors.HexColor("#1d4ed8"), spaceAfter=4)
    good_s = ParagraphStyle("good", parent=body_style,
                            textColor=rl_colors.HexColor("#15803d"))
    err_s  = ParagraphStyle("err",  parent=body_style,
                            textColor=rl_colors.HexColor("#b91c1c"))

    story = [
        Paragraph("🇬🇧 English Improvement Tool — Session Report", h1),
        Paragraph(f"Generated: {datetime.datetime.now().strftime('%Y-%m-%d  %H:%M')}",
                  body_style),
        HRFlowable(width="100%", thickness=1.5,
                   color=rl_colors.HexColor("#1e40af")),
        Spacer(1, 0.3*cm),
    ]

    if "original" in data:
        story.append(Paragraph("Check & Improve", h2))
        tbl_data = [
            ["Original",  data.get("original","")],
            ["Corrected", data.get("corrected","")],
            ["Score",     f"{data.get('score','')}/100  —  {data.get('grade','')}"],
            ["Errors",    str(data.get("errors",0))],
        ]
        tbl = Table(tbl_data, colWidths=[3.5*cm, 13*cm])
        tbl.setStyle(TableStyle([
            ("BACKGROUND", (0,0),(-1,-1), rl_colors.HexColor("#f1f5f9")),
            ("BACKGROUND", (0,0),(0,-1),  rl_colors.HexColor("#dbeafe")),
            ("FONTNAME",   (0,0),(0,-1), "Helvetica-Bold"),
            ("FONTSIZE",   (0,0),(-1,-1), 10),
            ("ROWBACKGROUNDS",(0,1),(-1,-1),
             [rl_colors.white, rl_colors.HexColor("#f8fafc")]),
            ("GRID", (0,0),(-1,-1), 0.5, rl_colors.HexColor("#e2e8f0")),
            ("VALIGN",(0,0),(-1,-1),"TOP"),
            ("LEFTPADDING",(0,0),(-1,-1),8),
            ("RIGHTPADDING",(0,0),(-1,-1),8),
            ("TOPPADDING",(0,0),(-1,-1),5),
            ("BOTTOMPADDING",(0,0),(-1,-1),5),
        ]))
        story += [tbl, Spacer(1, 0.4*cm)]

        errors = data.get("error_list", [])
        if errors:
            story.append(Paragraph(f"Grammar Errors  ({len(errors)} found)", h2))
            for i, e in enumerate(errors, 1):
                story.append(Paragraph(
                    f"<b>[{i}]</b> Error: <font color='#b91c1c'>{e.get('text','')}</font>", body_style))
                story.append(Paragraph(f"&nbsp;&nbsp;&nbsp;Rule: {e.get('rule','')}", body_style))
                story.append(Paragraph(f"&nbsp;&nbsp;&nbsp;Problem: {e.get('message','')}", body_style))
                if e.get("fixes"):
                    story.append(Paragraph(
                        f"&nbsp;&nbsp;&nbsp;<font color='#15803d'>Fix → {e['fixes']}</font>", body_style))
                story.append(Spacer(1, 0.2*cm))

        vocab = data.get("vocab", [])
        if vocab:
            story.append(Paragraph("Vocabulary Upgrades", h2))
            for word, alts in vocab:
                story.append(Paragraph(
                    f"<b>{word}</b>  →  {' | '.join(alts[:3])}", body_style))
            story.append(Spacer(1, 0.3*cm))

    hist = progress.get("history", [])
    if hist:
        story.append(Paragraph("Session History (last 30)", h2))
        rows = [["Date", "Score", "Errors", "Original Sentence"]]
        for e in reversed(hist[-30:]):
            snip = e["original"][:45] + ("…" if len(e["original"])>45 else "")
            rows.append([e["date"], f"{e['score']}/100", str(e["errors"]), snip])
        htbl = Table(rows, colWidths=[2.5*cm, 2*cm, 2*cm, 10*cm])
        htbl.setStyle(TableStyle([
            ("BACKGROUND", (0,0),(-1,0), rl_colors.HexColor("#1e40af")),
            ("TEXTCOLOR",  (0,0),(-1,0), rl_colors.white),
            ("FONTNAME",   (0,0),(-1,0), "Helvetica-Bold"),
            ("FONTSIZE",   (0,0),(-1,-1), 9),
            ("ROWBACKGROUNDS",(0,1),(-1,-1),
             [rl_colors.white, rl_colors.HexColor("#f8fafc")]),
            ("GRID",(0,0),(-1,-1),0.4, rl_colors.HexColor("#e2e8f0")),
            ("LEFTPADDING",(0,0),(-1,-1),6),
            ("RIGHTPADDING",(0,0),(-1,-1),6),
            ("TOPPADDING",(0,0),(-1,-1),4),
            ("BOTTOMPADDING",(0,0),(-1,-1),4),
        ]))
        story.append(htbl)

    doc.build(story)


# ═════════════════════════════════════════════════════════════
#  DEEP ANALYSIS POPUP WINDOW
# ═════════════════════════════════════════════════════════════
class DeepAnalysisWindow(ctk.CTkToplevel):
    """Modal window showing full grammar analysis, diffs, vocab, tips."""

    def __init__(self, parent, text: str, result: dict):
        super().__init__(parent)
        self.title("🔍 Deep Analysis")
        self.geometry("860x680")
        self.minsize(700, 520)
        self.configure(fg_color=PAL["bg"])
        self.grab_set()         # modal
        self.focus_force()

        self._result = result
        self._text   = text
        self._build(text, result)

    # ── build ────────────────────────────────────────────────
    def _build(self, text: str, r: dict):
        # ── header ──────────────────────────────────────────
        hdr = ctk.CTkFrame(self, fg_color=PAL["sidebar"], corner_radius=0)
        hdr.pack(fill="x")
        ctk.CTkLabel(hdr, text="🔍  Deep Grammar Analysis",
                     font=FONT_TITLE, text_color=PAL["accent"]).pack(
            side="left", padx=20, pady=14)
        ctk.CTkButton(hdr, text="📤 Export", width=90,
                      fg_color=PAL["accent2"], hover_color="#5b21b6",
                      command=self._export).pack(side="right", padx=12, pady=10)
        ctk.CTkButton(hdr, text="✕ Close", width=80,
                      fg_color=PAL["card"], hover_color=PAL["red"],
                      command=self.destroy).pack(side="right", padx=4, pady=10)

        # ── scrollable body ──────────────────────────────────
        scroll = ctk.CTkScrollableFrame(self, fg_color=PAL["bg"],
                                        scrollbar_button_color=PAL["accent"])
        scroll.pack(fill="both", expand=True, padx=16, pady=12)

        # ── score badge strip ────────────────────────────────
        badges = ctk.CTkFrame(scroll, fg_color=PAL["card"], corner_radius=12)
        badges.pack(fill="x", pady=(0,10))
        score, grade, scol = grammar_score(text, r.get("matches", []))
        self._badge(badges, "🏆 Score",    f"{score}/100", scol)
        self._badge(badges, "📝 Grade",    grade,          scol)
        lv, lc = readability_level(text)
        self._badge(badges, "📚 Level",    lv,             lc)
        fl, fl2 = flesch_score(text)
        self._badge(badges, "📖 Readability", f"{fl}/100 — {fl2}", PAL["cyan"])
        self._badge(badges, "📐 Type",     sentence_type(text), PAL["purple"])
        wc = len(text.split())
        self._badge(badges, "🔢 Words",    str(wc),        PAL["muted"])

        # ── original → corrected ────────────────────────────
        self._section(scroll, "🔹 Your Sentence")
        orig_box = ctk.CTkTextbox(scroll, height=60, font=FONT_MONO,
                                   fg_color=PAL["card2"], text_color=PAL["text"],
                                   border_color=PAL["border"], border_width=1)
        orig_box.pack(fill="x", padx=4, pady=(0,8))
        orig_box.insert("end", text)
        orig_box.configure(state="disabled")

        self._section(scroll, "🟢 AI-Corrected Sentence")
        corr_box = ctk.CTkTextbox(scroll, height=60, font=FONT_MONO,
                                   fg_color="#0f2a1c", text_color=PAL["green"],
                                   border_color=PAL["green"], border_width=1)
        corr_box.pack(fill="x", padx=4, pady=(0,8))
        corr_box.insert("end", r.get("corrected", text))
        corr_box.configure(state="disabled")

        # ── word diff ────────────────────────────────────────
        corrected = r.get("corrected", text)
        diff = list(difflib.ndiff(text.split(), corrected.split()))
        removed = [w[2:] for w in diff if w.startswith("- ")]
        added   = [w[2:] for w in diff if w.startswith("+ ")]
        if removed or added:
            self._section(scroll, "🟡 Word-Level Changes")
            df = ctk.CTkFrame(scroll, fg_color=PAL["card2"], corner_radius=8)
            df.pack(fill="x", padx=4, pady=(0,10))
            if removed:
                ctk.CTkLabel(df, text="Removed:", font=("Segoe UI",10,"bold"),
                             text_color=PAL["red"]).pack(anchor="w",padx=10,pady=(8,0))
                ctk.CTkLabel(df, text=" ".join(removed), font=FONT_MONO,
                             text_color=PAL["red"]).pack(anchor="w",padx=18)
            if added:
                ctk.CTkLabel(df, text="Added:", font=("Segoe UI",10,"bold"),
                             text_color=PAL["green"]).pack(anchor="w",padx=10,pady=(4,0))
                ctk.CTkLabel(df, text=" ".join(added), font=FONT_MONO,
                             text_color=PAL["green"]).pack(anchor="w",padx=18,pady=(0,8))

        # ── grammar errors ───────────────────────────────────
        matches = r.get("matches", [])
        self._section(scroll, f"🔴 Grammar Errors  ({len(matches)} found)")
        if not matches:
            self._chip(scroll, "✅ No grammar errors detected!", PAL["green"])
        else:
            for i, m in enumerate(matches, 1):
                err_text = text[m.offset: m.offset + m.error_length]
                card = ctk.CTkFrame(scroll, fg_color=PAL["card"],
                                    corner_radius=8, border_color=PAL["red"],
                                    border_width=1)
                card.pack(fill="x", padx=4, pady=3)
                top = ctk.CTkFrame(card, fg_color="transparent")
                top.pack(fill="x", padx=10, pady=(8,2))
                ctk.CTkLabel(top, text=f"[{i}]", font=("Segoe UI",11,"bold"),
                             text_color=PAL["red"],
                             width=30).pack(side="left")
                ctk.CTkLabel(top, text=repr(err_text),
                             font=FONT_MONO, text_color=PAL["red"]).pack(side="left",padx=6)
                ctk.CTkLabel(top, text=f"• {m.category}",
                             font=FONT_SMALL, text_color=PAL["muted"]).pack(side="right")
                ctk.CTkLabel(card, text=m.message,
                             font=FONT_BODY, text_color=PAL["text"],
                             wraplength=700, justify="left").pack(anchor="w",padx=18)
                ctk.CTkLabel(card, text=f"Rule: {m.rule_id}",
                             font=FONT_SMALL, text_color=PAL["muted"]).pack(anchor="w",padx=18)
                if m.replacements:
                    fixes = " / ".join(m.replacements[:5])
                    ctk.CTkLabel(card, text=f"✏️  Fix  →  {fixes}",
                                 font=FONT_BODY, text_color=PAL["green"]).pack(
                        anchor="w", padx=18, pady=(2,8))

        # ── vocab upgrades ───────────────────────────────────
        vocab = r.get("vocab", [])
        if vocab:
            self._section(scroll, "📚 Vocabulary Upgrades")
            vf = ctk.CTkFrame(scroll, fg_color=PAL["card"], corner_radius=8)
            vf.pack(fill="x", padx=4, pady=(0,10))
            for word, alts in vocab:
                row = ctk.CTkFrame(vf, fg_color="transparent")
                row.pack(fill="x", padx=12, pady=3)
                ctk.CTkLabel(row, text=word, font=("Segoe UI",11,"bold"),
                             text_color=PAL["yellow"],
                             width=120).pack(side="left")
                ctk.CTkLabel(row, text="→", text_color=PAL["muted"],
                             font=FONT_BODY).pack(side="left", padx=6)
                ctk.CTkLabel(row, text="  |  ".join(alts[:3]),
                             text_color=PAL["cyan"],
                             font=FONT_BODY).pack(side="left")

        # ── learning tips ────────────────────────────────────
        self._section(scroll, "🧠 Learning Tips")
        tips_frame = ctk.CTkFrame(scroll, fg_color=PAL["card"], corner_radius=8)
        tips_frame.pack(fill="x", padx=4, pady=(0,10))
        seen: set[str] = set()
        tips_added = 0
        for m in matches:
            if m.message not in seen:
                ctk.CTkLabel(tips_frame,
                             text=f"• {m.message}",
                             font=FONT_BODY, text_color=PAL["text"],
                             wraplength=700, justify="left").pack(
                    anchor="w", padx=14, pady=3)
                seen.add(m.message)
                tips_added += 1
        if not matches:
            ctk.CTkLabel(tips_frame, text="✅ Grammatically correct!",
                         font=FONT_BODY, text_color=PAL["green"]).pack(
                anchor="w", padx=14, pady=8)
        if _PASSIVE_RE.search(text):
            ctk.CTkLabel(tips_frame,
                         text="💡 Prefer active voice:\n   'The report was written by her'  →  'She wrote the report'",
                         font=FONT_BODY, text_color=PAL["cyan"],
                         justify="left").pack(anchor="w", padx=14, pady=(4,8))

        # ── passive voice / length warnings ─────────────────
        warns = []
        if _PASSIVE_RE.search(text):
            warns.append("⚠️  Passive voice detected — consider rewriting in active voice.")
        if wc > 30:
            warns.append("⚠️  Long sentence — consider splitting into two shorter ones.")
        if wc < 5:
            warns.append("💡  Try writing longer, more complete sentences.")
        if warns:
            self._section(scroll, "⚠️  Warnings")
            for w in warns:
                self._chip(scroll, w, PAL["yellow"])

    # ── helpers ──────────────────────────────────────────────
    def _section(self, parent, title: str):
        ctk.CTkLabel(parent, text=title,
                     font=("Segoe UI", 12, "bold"),
                     text_color=PAL["accent"]).pack(anchor="w", padx=4, pady=(12,4))

    def _badge(self, parent, label: str, value: str, color: str):
        f = ctk.CTkFrame(parent, fg_color=PAL["card2"], corner_radius=8)
        f.pack(side="left", padx=6, pady=10)
        ctk.CTkLabel(f, text=label, font=FONT_SMALL,
                     text_color=PAL["muted"]).pack(padx=10, pady=(6,0))
        ctk.CTkLabel(f, text=value, font=("Segoe UI", 10, "bold"),
                     text_color=color).pack(padx=10, pady=(0,6))

    def _chip(self, parent, text: str, color: str):
        ctk.CTkLabel(parent, text=text, font=FONT_BODY,
                     text_color=color).pack(anchor="w", padx=12, pady=4)

    def _export(self):
        fp = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf"), ("Text", "*.txt")],
            title="Export Analysis",
            initialfile=f"analysis_{datetime.date.today()}.pdf",
        )
        if not fp: return
        try:
            if fp.endswith(".pdf"):
                export_to_pdf(self._result, fp)
            else:
                export_to_txt(self._result, fp)
            messagebox.showinfo("Exported", f"Saved to:\n{fp}", parent=self)
        except Exception as e:
            messagebox.showerror("Export Error", str(e), parent=self)


# ═════════════════════════════════════════════════════════════
#  MAIN APPLICATION
# ═════════════════════════════════════════════════════════════
class App(ctk.CTk):

    def __init__(self):
        super().__init__()
        self.title("🇬🇧  English Improvement Tool")
        self.geometry("1100x720")
        self.minsize(900, 600)
        self.configure(fg_color=PAL["bg"])

        self._last_result: dict = {}          # store last analysis for export
        self._practice_score  = [0, 0]        # [correct, total]
        self._flash_score     = [0, 0]
        self._flash_pool: list = []
        self._flash_idx   = 0
        self._build_layout()
        self._show_page("check")

    # ════════════════════════════════════════════════════════
    #  LAYOUT SKELETON
    # ════════════════════════════════════════════════════════
    def _build_layout(self):
        # ── top bar ─────────────────────────────────────────
        topbar = ctk.CTkFrame(self, fg_color=PAL["sidebar"],
                              corner_radius=0, height=52)
        topbar.pack(fill="x", side="top")
        topbar.pack_propagate(False)
        ctk.CTkLabel(topbar, text="🇬🇧  English Improvement Tool",
                     font=FONT_TITLE,
                     text_color=PAL["accent"]).pack(side="left", padx=20)
        ctk.CTkButton(topbar, text="📤 Export Session",
                      width=130, height=32,
                      fg_color=PAL["accent2"], hover_color="#5b21b6",
                      command=self._export_session).pack(side="right", padx=12, pady=10)

        # ── body row ─────────────────────────────────────────
        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True)

        # ── sidebar ──────────────────────────────────────────
        sidebar = ctk.CTkFrame(body, fg_color=PAL["sidebar"],
                               width=190, corner_radius=0)
        sidebar.pack(fill="y", side="left")
        sidebar.pack_propagate(False)

        NAV = [
            ("✍️  Check & Improve",  "check"),
            ("✏️  Practice Exercises","practice"),
            ("💡  Writing Tips",      "tips"),
            ("🔁  Compare Sentences", "compare"),
            ("📊  Progress Report",   "progress"),
            ("📚  Vocabulary Cards",  "flashcards"),
            ("📋  History",           "history"),
        ]
        self._nav_btns: dict[str, ctk.CTkButton] = {}
        ctk.CTkLabel(sidebar, text="NAVIGATION",
                     font=FONT_SMALL, text_color=PAL["muted"]).pack(
            anchor="w", padx=16, pady=(18,6))

        for label, key in NAV:
            btn = ctk.CTkButton(
                sidebar, text=label, anchor="w",
                font=("Segoe UI", 11), height=38,
                fg_color="transparent",
                hover_color=PAL["hover"],
                text_color=PAL["text"],
                corner_radius=8,
                command=lambda k=key: self._show_page(k),
            )
            btn.pack(fill="x", padx=8, pady=2)
            self._nav_btns[key] = btn

        # ── main frame container ─────────────────────────────
        self._main = ctk.CTkFrame(body, fg_color=PAL["bg"], corner_radius=0)
        self._main.pack(fill="both", expand=True)

        # ── build all pages ──────────────────────────────────
        self._pages: dict[str, ctk.CTkFrame] = {}
        self._pages["check"]      = self._build_check_page()
        self._pages["practice"]   = self._build_practice_page()
        self._pages["tips"]       = self._build_tips_page()
        self._pages["compare"]    = self._build_compare_page()
        self._pages["progress"]   = self._build_progress_page()
        self._pages["flashcards"] = self._build_flashcards_page()
        self._pages["history"]    = self._build_history_page()

    # ════════════════════════════════════════════════════════
    #  PAGE NAVIGATION
    # ════════════════════════════════════════════════════════
    def _show_page(self, key: str):
        for p in self._pages.values():
            p.pack_forget()
        self._pages[key].pack(fill="both", expand=True)

        for k, btn in self._nav_btns.items():
            if k == key:
                btn.configure(fg_color=PAL["accent"],
                              text_color="white")
            else:
                btn.configure(fg_color="transparent",
                              text_color=PAL["text"])

        if key == "progress":  self._refresh_progress()
        if key == "history":   self._refresh_history()

    # ════════════════════════════════════════════════════════
    #  PAGE: CHECK & IMPROVE
    # ════════════════════════════════════════════════════════
    def _build_check_page(self) -> ctk.CTkFrame:
        page = ctk.CTkFrame(self._main, fg_color=PAL["bg"])

        # header
        h = ctk.CTkFrame(page, fg_color="transparent")
        h.pack(fill="x", padx=24, pady=(20,8))
        ctk.CTkLabel(h, text="✍️  Check & Improve",
                     font=FONT_TITLE, text_color=PAL["text"]).pack(side="left")

        # ── deep analysis checkbox ───────────────────────────
        self._deep_var = ctk.BooleanVar(value=False)
        self._deep_cb  = ctk.CTkCheckBox(
            h, text="🔍 Deep Analysis (opens detail window)",
            variable=self._deep_var,
            font=("Segoe UI", 11),
            text_color=PAL["cyan"],
            checkbox_height=20, checkbox_width=20,
            fg_color=PAL["accent"],
        )
        self._deep_cb.pack(side="right", padx=6)

        # ── input area ───────────────────────────────────────
        ctk.CTkLabel(page, text="Enter your sentence or paragraph:",
                     font=FONT_BODY, text_color=PAL["muted"]).pack(
            anchor="w", padx=24)
        self._check_input = ctk.CTkTextbox(
            page, height=120, font=FONT_MONO,
            fg_color=PAL["card"], text_color=PAL["text"],
            border_color=PAL["border"], border_width=1,
            corner_radius=8)
        self._check_input.pack(fill="x", padx=24, pady=(4,10))

        # ── buttons row ──────────────────────────────────────
        btn_row = ctk.CTkFrame(page, fg_color="transparent")
        btn_row.pack(fill="x", padx=24, pady=(0,12))
        ctk.CTkButton(btn_row, text="🚀 Check", width=110,
                      fg_color=PAL["accent"], hover_color="#2563eb",
                      font=("Segoe UI",12,"bold"),
                      command=self._run_check).pack(side="left", padx=(0,8))
        ctk.CTkButton(btn_row, text="🔊 Speak", width=90,
                      fg_color=PAL["card"], hover_color=PAL["hover"],
                      command=self._speak_corrected).pack(side="left", padx=4)
        ctk.CTkButton(btn_row, text="🧹 Clear", width=90,
                      fg_color=PAL["card"], hover_color=PAL["hover"],
                      command=self._clear_check).pack(side="left", padx=4)
        self._check_status = ctk.CTkLabel(btn_row, text="",
                                          font=FONT_BODY,
                                          text_color=PAL["muted"])
        self._check_status.pack(side="left", padx=12)

        # ── quick result card ────────────────────────────────
        ctk.CTkLabel(page, text="Quick Result:", font=FONT_BODY,
                     text_color=PAL["muted"]).pack(anchor="w", padx=24)

        qcard = ctk.CTkFrame(page, fg_color=PAL["card"], corner_radius=10,
                             border_color=PAL["border"], border_width=1)
        qcard.pack(fill="x", padx=24, pady=(4,0))

        row1 = ctk.CTkFrame(qcard, fg_color="transparent")
        row1.pack(fill="x", padx=12, pady=(10,4))
        ctk.CTkLabel(row1, text="Corrected:", font=("Segoe UI",10,"bold"),
                     text_color=PAL["muted"], width=90).pack(side="left")
        self._quick_corrected = ctk.CTkLabel(
            row1, text="—", font=FONT_MONO,
            text_color=PAL["green"], wraplength=700, justify="left")
        self._quick_corrected.pack(side="left", padx=6)

        row2 = ctk.CTkFrame(qcard, fg_color="transparent")
        row2.pack(fill="x", padx=12, pady=(0,10))
        ctk.CTkLabel(row2, text="Score:", font=("Segoe UI",10,"bold"),
                     text_color=PAL["muted"], width=90).pack(side="left")
        self._quick_score = ctk.CTkLabel(row2, text="—",
                                          font=("Segoe UI",11,"bold"),
                                          text_color=PAL["cyan"])
        self._quick_score.pack(side="left", padx=6)
        self._quick_errors = ctk.CTkLabel(row2, text="",
                                           font=FONT_BODY,
                                           text_color=PAL["red"])
        self._quick_errors.pack(side="left", padx=12)

        # ── progress bar for score ────────────────────────────
        self._score_bar = ctk.CTkProgressBar(page, height=6,
                                              fg_color=PAL["card2"],
                                              progress_color=PAL["accent"])
        self._score_bar.set(0)
        self._score_bar.pack(fill="x", padx=24, pady=(8,16))

        return page

    def _run_check(self):
        text = self._check_input.get("1.0", "end").strip()
        if not text:
            self._check_status.configure(text="⚠ Please enter some text.",
                                          text_color=PAL["red"])
            return
        self._check_status.configure(text="⏳ Analysing…", text_color=PAL["yellow"])
        self.update_idletasks()

        def _work():
            try:
                tool    = get_grammar_tool()
                matches = tool.check(text)
                corrected = ai_correct(text)
                score, grade, scol = grammar_score(text, matches)
                vocab = suggest_vocabulary(text)

                error_list = []
                for m in matches:
                    error_list.append({
                        "text":    text[m.offset: m.offset + m.error_length],
                        "rule":    m.rule_id,
                        "message": m.message,
                        "category":m.category,
                        "fixes":   " / ".join(m.replacements[:5]) if m.replacements else "",
                    })

                result = {
                    "original":   text,
                    "corrected":  corrected,
                    "matches":    matches,
                    "score":      score,
                    "grade":      grade,
                    "errors":     len(matches),
                    "error_list": error_list,
                    "vocab":      vocab,
                }
                self._last_result = result

                # persist
                progress["sentences_checked"]      += 1
                progress["total_errors_detected"]  += len(matches)
                progress["scores"].append(score)
                progress["common_mistakes"].extend(
                    [m.category for m in matches])
                progress["history"].append({
                    "date":      str(datetime.date.today()),
                    "original":  text,
                    "corrected": corrected,
                    "score":     score,
                    "errors":    len(matches),
                })
                save_progress(progress)

                self.after(0, lambda: self._update_quick(result, scol))
                if self._deep_var.get():
                    self.after(0, lambda: DeepAnalysisWindow(self, text, result))
            except Exception as e:
                self.after(0, lambda: self._check_status.configure(
                    text=f"❌ {e}", text_color=PAL["red"]))

        threading.Thread(target=_work, daemon=True).start()

    def _update_quick(self, r: dict, scol: str):
        self._quick_corrected.configure(text=r["corrected"])
        self._quick_score.configure(text=f"{r['score']}/100  —  {r['grade']}",
                                     text_color=scol)
        errs = r["errors"]
        self._quick_errors.configure(
            text=f"({errs} error{'s' if errs!=1 else ''})",
            text_color=PAL["red"] if errs else PAL["green"])
        self._score_bar.set(r["score"] / 100)
        self._score_bar.configure(
            progress_color=scol)
        self._check_status.configure(
            text="✅ Done!" + ("  •  Open checkbox for deep analysis." if not self._deep_var.get() else ""),
            text_color=PAL["green"])

    def _speak_corrected(self):
        if not self._last_result.get("corrected"):
            return
        if not HAS_TTS:
            messagebox.showinfo("TTS", "pyttsx3 not installed.\nRun: pip install pyttsx3")
            return
        def _s():
            with _tts_lock:
                try:
                    e = pyttsx3.init()
                    e.setProperty("rate", 150)
                    e.say(self._last_result["corrected"])
                    e.runAndWait()
                except Exception:
                    pass
        threading.Thread(target=_s, daemon=True).start()

    def _clear_check(self):
        self._check_input.delete("1.0", "end")
        self._quick_corrected.configure(text="—")
        self._quick_score.configure(text="—")
        self._quick_errors.configure(text="")
        self._score_bar.set(0)
        self._check_status.configure(text="")

    # ════════════════════════════════════════════════════════
    #  PAGE: PRACTICE
    # ════════════════════════════════════════════════════════
    def _build_practice_page(self) -> ctk.CTkFrame:
        page = ctk.CTkFrame(self._main, fg_color=PAL["bg"])
        ctk.CTkLabel(page, text="✏️  Practice Exercises",
                     font=FONT_TITLE, text_color=PAL["text"]).pack(
            anchor="w", padx=24, pady=(20,8))

        # difficulty selector
        diff_row = ctk.CTkFrame(page, fg_color="transparent")
        diff_row.pack(fill="x", padx=24, pady=(0,12))
        ctk.CTkLabel(diff_row, text="Difficulty:", font=FONT_BODY,
                     text_color=PAL["muted"]).pack(side="left")
        self._diff_var = ctk.StringVar(value="Beginner")
        for d in ("Beginner", "Intermediate", "Advanced"):
            ctk.CTkRadioButton(diff_row, text=d, value=d,
                               variable=self._diff_var,
                               font=FONT_BODY,
                               text_color=PAL["text"],
                               fg_color=PAL["accent"]).pack(side="left", padx=12)
        ctk.CTkButton(diff_row, text="▶ Start", width=90,
                      fg_color=PAL["accent"],
                      command=self._start_practice).pack(side="right", padx=0)

        # question display
        self._prac_q_frame = ctk.CTkFrame(page, fg_color=PAL["card"],
                                           corner_radius=10)
        self._prac_q_frame.pack(fill="x", padx=24, pady=(0,12))
        self._prac_q_num = ctk.CTkLabel(
            self._prac_q_frame, text="Q —",
            font=("Segoe UI",11,"bold"), text_color=PAL["accent"])
        self._prac_q_num.pack(anchor="w", padx=16, pady=(12,0))
        self._prac_q_text = ctk.CTkLabel(
            self._prac_q_frame, text="Press Start to begin.",
            font=("Segoe UI",14), text_color=PAL["text"],
            wraplength=700)
        self._prac_q_text.pack(anchor="w", padx=16, pady=(4,12))

        # answer entry
        ans_row = ctk.CTkFrame(page, fg_color="transparent")
        ans_row.pack(fill="x", padx=24, pady=(0,10))
        self._prac_ans = ctk.CTkEntry(ans_row, placeholder_text="Type your answer…",
                                       font=FONT_MONO,
                                       fg_color=PAL["card"],
                                       border_color=PAL["border"],
                                       width=300)
        self._prac_ans.pack(side="left", padx=(0,10))
        self._prac_ans.bind("<Return>", lambda e: self._submit_practice())
        ctk.CTkButton(ans_row, text="✔ Submit", width=100,
                      fg_color=PAL["green"], hover_color="#16a34a",
                      command=self._submit_practice).pack(side="left")
        ctk.CTkButton(ans_row, text="⏭ Skip", width=80,
                      fg_color=PAL["card"], hover_color=PAL["hover"],
                      command=self._next_practice).pack(side="left", padx=8)

        # feedback
        self._prac_fb = ctk.CTkLabel(page, text="", font=FONT_BODY,
                                      text_color=PAL["text"])
        self._prac_fb.pack(anchor="w", padx=24)

        # explanation
        self._prac_exp = ctk.CTkLabel(page, text="", font=FONT_BODY,
                                       text_color=PAL["cyan"],
                                       wraplength=800)
        self._prac_exp.pack(anchor="w", padx=24, pady=(2,12))

        # score strip
        self._prac_score_lbl = ctk.CTkLabel(
            page, text="Score: —", font=("Segoe UI",12,"bold"),
            text_color=PAL["muted"])
        self._prac_score_lbl.pack(anchor="w", padx=24)

        self._prac_pool: list = []
        self._prac_idx  = 0
        return page

    def _start_practice(self):
        diff = self._diff_var.get()
        self._prac_pool = random.sample(EXERCISES[diff], len(EXERCISES[diff]))
        self._prac_idx  = 0
        self._practice_score = [0, 0]
        self._show_practice_q()

    def _show_practice_q(self):
        if self._prac_idx >= len(self._prac_pool):
            c, t = self._practice_score
            pct  = round(c/max(t,1)*100)
            self._prac_q_num.configure(text="🏁 Finished!")
            self._prac_q_text.configure(
                text=f"Score: {c}/{t}  ({pct}%)  — Great work!")
            self._prac_fb.configure(text="")
            self._prac_exp.configure(text="")
            return
        q, _, _ = self._prac_pool[self._prac_idx]
        n = self._prac_idx + 1
        self._prac_q_num.configure(text=f"Q {n} / {len(self._prac_pool)}")
        self._prac_q_text.configure(text=q)
        self._prac_ans.delete(0, "end")
        self._prac_fb.configure(text="")
        self._prac_exp.configure(text="")

    def _submit_practice(self):
        if self._prac_idx >= len(self._prac_pool): return
        user = self._prac_ans.get().strip()
        _, ans, exp = self._prac_pool[self._prac_idx]
        self._practice_score[1] += 1
        progress["practice_attempts"] += 1
        if user.lower() == ans.lower():
            self._prac_fb.configure(text="✅  Correct!", text_color=PAL["green"])
            self._practice_score[0] += 1
            progress["practice_correct"] += 1
        else:
            self._prac_fb.configure(
                text=f"❌  Wrong.  Answer: {ans}", text_color=PAL["red"])
        self._prac_exp.configure(text=f"💡  {exp}")
        c, t = self._practice_score
        pct = round(c/max(t,1)*100)
        self._prac_score_lbl.configure(
            text=f"Score: {c}/{t}  ({pct}%)",
            text_color=PAL["green"] if pct>=70 else (PAL["yellow"] if pct>=40 else PAL["red"]))
        save_progress(progress)

    def _next_practice(self):
        self._prac_idx += 1
        self._show_practice_q()

    # ════════════════════════════════════════════════════════
    #  PAGE: WRITING TIPS
    # ════════════════════════════════════════════════════════
    def _build_tips_page(self) -> ctk.CTkFrame:
        page = ctk.CTkFrame(self._main, fg_color=PAL["bg"])
        hrow = ctk.CTkFrame(page, fg_color="transparent")
        hrow.pack(fill="x", padx=24, pady=(20,8))
        ctk.CTkLabel(hrow, text="💡  Writing Tips",
                     font=FONT_TITLE, text_color=PAL["text"]).pack(side="left")
        ctk.CTkButton(hrow, text="🔀 Shuffle", width=90,
                      fg_color=PAL["accent"], hover_color="#2563eb",
                      command=self._shuffle_tips).pack(side="right")

        scroll = ctk.CTkScrollableFrame(page, fg_color=PAL["bg"])
        scroll.pack(fill="both", expand=True, padx=16, pady=8)
        self._tips_frame = scroll
        self._render_tips()
        return page

    def _render_tips(self, tips=None):
        for w in self._tips_frame.winfo_children():
            w.destroy()
        tips = tips or WRITING_TIPS
        for i, (title, example) in enumerate(tips, 1):
            card = ctk.CTkFrame(self._tips_frame, fg_color=PAL["card"],
                                corner_radius=8,
                                border_color=PAL["border"], border_width=1)
            card.pack(fill="x", padx=4, pady=4)
            ctk.CTkLabel(card, text=f"{i}.  {title}",
                         font=("Segoe UI",12,"bold"),
                         text_color=PAL["yellow"]).pack(anchor="w", padx=14, pady=(10,2))
            ctk.CTkLabel(card, text=f"→  {example}",
                         font=FONT_BODY, text_color=PAL["text"],
                         wraplength=780, justify="left").pack(
                anchor="w", padx=24, pady=(0,10))

    def _shuffle_tips(self):
        tips = WRITING_TIPS.copy()
        random.shuffle(tips)
        self._render_tips(tips)

    # ════════════════════════════════════════════════════════
    #  PAGE: COMPARE SENTENCES
    # ════════════════════════════════════════════════════════
    def _build_compare_page(self) -> ctk.CTkFrame:
        page = ctk.CTkFrame(self._main, fg_color=PAL["bg"])
        ctk.CTkLabel(page, text="🔁  Compare Sentences",
                     font=FONT_TITLE, text_color=PAL["text"]).pack(
            anchor="w", padx=24, pady=(20,8))

        for lbl, attr in (("Sentence A:", "_cmp_a"), ("Sentence B:", "_cmp_b")):
            ctk.CTkLabel(page, text=lbl, font=FONT_BODY,
                         text_color=PAL["muted"]).pack(anchor="w", padx=24)
            e = ctk.CTkEntry(page, font=FONT_MONO,
                             fg_color=PAL["card"],
                             border_color=PAL["border"],
                             placeholder_text="Type sentence…")
            e.pack(fill="x", padx=24, pady=(2,10))
            setattr(self, attr, e)

        ctk.CTkButton(page, text="🔁 Compare", width=120,
                      fg_color=PAL["accent"], hover_color="#2563eb",
                      command=self._run_compare).pack(anchor="w", padx=24)

        self._cmp_result = ctk.CTkScrollableFrame(page, fg_color=PAL["bg"],
                                                   height=300)
        self._cmp_result.pack(fill="both", expand=True, padx=16, pady=12)
        return page

    def _run_compare(self):
        s1 = self._cmp_a.get().strip()
        s2 = self._cmp_b.get().strip()
        if not s1 or not s2:
            messagebox.showwarning("Compare", "Please enter both sentences.")
            return
        for w in self._cmp_result.winfo_children():
            w.destroy()
        lbl = ctk.CTkLabel(self._cmp_result, text="⏳ Checking…",
                            font=FONT_BODY, text_color=PAL["yellow"])
        lbl.pack()
        self.update_idletasks()

        def _work():
            tool = get_grammar_tool()
            results = []
            for sent in (s1, s2):
                m          = tool.check(sent)
                sc, gr, gc = grammar_score(sent, m)
                lv, lc     = readability_level(sent)
                fl, fl2    = flesch_score(sent)
                results.append((sent, m, sc, gr, gc, lv, lc, fl, fl2))
            self.after(0, lambda: self._show_compare(results))
        threading.Thread(target=_work, daemon=True).start()

    def _show_compare(self, results):
        for w in self._cmp_result.winfo_children():
            w.destroy()
        for i, (sent, m, sc, gr, gc, lv, lc, fl, fl2) in enumerate(results, 1):
            card = ctk.CTkFrame(self._cmp_result, fg_color=PAL["card"],
                                corner_radius=10,
                                border_color=PAL["border"], border_width=1)
            card.pack(fill="x", padx=4, pady=6)
            ctk.CTkLabel(card, text=f"Sentence {chr(64+i)}",
                         font=("Segoe UI",12,"bold"),
                         text_color=PAL["accent"]).pack(anchor="w", padx=14, pady=(10,2))
            ctk.CTkLabel(card, text=sent, font=FONT_MONO,
                         text_color=PAL["text"],
                         wraplength=700, justify="left").pack(anchor="w", padx=14)
            row = ctk.CTkFrame(card, fg_color="transparent")
            row.pack(fill="x", padx=14, pady=(6,10))
            for label, val, col in (
                ("Score",  f"{sc}/100", gc),
                ("Grade",  gr,          gc),
                ("Errors", str(len(m)), PAL["red"] if m else PAL["green"]),
                ("Level",  lv,          lc),
                ("Flesch", f"{fl}/100", PAL["cyan"]),
            ):
                f = ctk.CTkFrame(row, fg_color=PAL["card2"], corner_radius=6)
                f.pack(side="left", padx=4)
                ctk.CTkLabel(f, text=label, font=FONT_SMALL,
                             text_color=PAL["muted"]).pack(padx=8, pady=(4,0))
                ctk.CTkLabel(f, text=val, font=("Segoe UI",10,"bold"),
                             text_color=col).pack(padx=8, pady=(0,4))

        errs = [len(r[1]) for r in results]
        verdict_frame = ctk.CTkFrame(self._cmp_result, fg_color=PAL["card2"],
                                      corner_radius=8)
        verdict_frame.pack(fill="x", padx=4, pady=4)
        if errs[0] < errs[1]:
            v, vc = "🏆 Sentence A is grammatically better.", PAL["green"]
        elif errs[1] < errs[0]:
            v, vc = "🏆 Sentence B is grammatically better.", PAL["green"]
        else:
            v, vc = "🤝 Both sentences are equally correct.", PAL["cyan"]
        ctk.CTkLabel(verdict_frame, text=v, font=("Segoe UI",13,"bold"),
                     text_color=vc).pack(padx=14, pady=12)

    # ════════════════════════════════════════════════════════
    #  PAGE: PROGRESS REPORT
    # ════════════════════════════════════════════════════════
    def _build_progress_page(self) -> ctk.CTkFrame:
        page = ctk.CTkFrame(self._main, fg_color=PAL["bg"])
        ctk.CTkLabel(page, text="📊  Progress Report",
                     font=FONT_TITLE, text_color=PAL["text"]).pack(
            anchor="w", padx=24, pady=(20,8))
        self._prog_scroll = ctk.CTkScrollableFrame(page, fg_color=PAL["bg"])
        self._prog_scroll.pack(fill="both", expand=True, padx=16, pady=8)
        return page

    def _refresh_progress(self):
        for w in self._prog_scroll.winfo_children():
            w.destroy()
        p = progress

        # stat cards
        stats = [
            ("🗓 Sessions",        str(p["sessions"]),            PAL["accent"]),
            ("📝 Sentences",       str(p["sentences_checked"]),   PAL["cyan"]),
            ("🔴 Total Errors",    str(p["total_errors_detected"]), PAL["red"]),
            ("🎯 Practice Qs",     str(p.get("practice_attempts",0)), PAL["purple"]),
        ]
        srow = ctk.CTkFrame(self._prog_scroll, fg_color="transparent")
        srow.pack(fill="x", pady=(0,12))
        for label, val, color in stats:
            f = ctk.CTkFrame(srow, fg_color=PAL["card"], corner_radius=10)
            f.pack(side="left", expand=True, fill="x", padx=6)
            ctk.CTkLabel(f, text=val, font=("Segoe UI",26,"bold"),
                         text_color=color).pack(pady=(14,0))
            ctk.CTkLabel(f, text=label, font=FONT_SMALL,
                         text_color=PAL["muted"]).pack(pady=(0,12))

        scores = p.get("scores", [])
        if scores:
            avg  = round(sum(scores)/len(scores))
            best = max(scores)
            acol = PAL["green"] if avg>=75 else (PAL["yellow"] if avg>=50 else PAL["red"])
            # score bar
            bar_card = ctk.CTkFrame(self._prog_scroll, fg_color=PAL["card"],
                                    corner_radius=10)
            bar_card.pack(fill="x", padx=4, pady=4)
            ctk.CTkLabel(bar_card, text="📈 Average Grammar Score",
                         font=("Segoe UI",12,"bold"),
                         text_color=PAL["accent"]).pack(anchor="w", padx=14, pady=(12,4))
            bar_row = ctk.CTkFrame(bar_card, fg_color="transparent")
            bar_row.pack(fill="x", padx=14, pady=(0,12))
            bar = ctk.CTkProgressBar(bar_row, height=14,
                                      fg_color=PAL["card2"],
                                      progress_color=acol)
            bar.set(avg/100)
            bar.pack(side="left", fill="x", expand=True, padx=(0,12))
            ctk.CTkLabel(bar_row, text=f"{avg}/100  —  Best: {best}/100",
                         font=("Segoe UI",11,"bold"),
                         text_color=acol).pack(side="left")

            # trend (mini canvas chart)
            trend = scores[-10:]
            if len(trend) >= 2:
                trend_card = ctk.CTkFrame(self._prog_scroll, fg_color=PAL["card"],
                                          corner_radius=10)
                trend_card.pack(fill="x", padx=4, pady=4)
                ctk.CTkLabel(trend_card, text="📉 Score Trend (last 10)",
                             font=("Segoe UI",12,"bold"),
                             text_color=PAL["accent"]).pack(anchor="w", padx=14, pady=(12,4))
                c = tk.Canvas(trend_card, height=80, bg=PAL["card"],
                              highlightthickness=0)
                c.pack(fill="x", padx=14, pady=(0,14))
                c.update_idletasks()
                W = c.winfo_width() or 600
                H = 70
                n  = len(trend)
                mn, mx = min(trend), max(trend)
                rng = max(mx - mn, 1)
                pts = []
                for j, s in enumerate(trend):
                    x = 20 + j*(W-40)/(n-1)
                    y = H - 10 - (s-mn)/(rng)*(H-20)
                    pts.extend([x, y])
                if len(pts) >= 4:
                    c.create_line(*pts, fill=PAL["accent"], width=2, smooth=True)
                for j, s in enumerate(trend):
                    x = 20 + j*(W-40)/(n-1)
                    y = H - 10 - (s-mn)/(rng)*(H-20)
                    c.create_oval(x-4,y-4,x+4,y+4, fill=PAL["accent2"],
                                  outline=PAL["accent"])
                    c.create_text(x, y-12, text=str(s),
                                  fill=PAL["text"], font=("Segoe UI",8))

        # practice accuracy
        if p.get("practice_attempts",0) > 0:
            pct  = round(p["practice_correct"]/p["practice_attempts"]*100)
            pcol = PAL["green"] if pct>=70 else (PAL["yellow"] if pct>=40 else PAL["red"])
            pc = ctk.CTkFrame(self._prog_scroll, fg_color=PAL["card"],
                              corner_radius=10)
            pc.pack(fill="x", padx=4, pady=4)
            ctk.CTkLabel(pc, text=f"✏️  Practice Accuracy:  {pct}%",
                         font=("Segoe UI",12,"bold"),
                         text_color=pcol).pack(anchor="w", padx=14, pady=12)

        # top mistakes
        mistakes = p.get("common_mistakes",[])
        if mistakes:
            top = Counter(mistakes).most_common(5)
            mc = ctk.CTkFrame(self._prog_scroll, fg_color=PAL["card"],
                              corner_radius=10)
            mc.pack(fill="x", padx=4, pady=4)
            ctk.CTkLabel(mc, text="⚠️  Most Common Mistake Types",
                         font=("Segoe UI",12,"bold"),
                         text_color=PAL["yellow"]).pack(anchor="w",padx=14,pady=(12,4))
            for mistake, count in top:
                mrow = ctk.CTkFrame(mc, fg_color="transparent")
                mrow.pack(fill="x", padx=14, pady=2)
                ctk.CTkLabel(mrow, text=f"• {mistake}",
                             font=FONT_BODY, text_color=PAL["red"]).pack(side="left")
                ctk.CTkLabel(mrow, text=f"({count}×)",
                             font=FONT_SMALL, text_color=PAL["muted"]).pack(side="left",padx=8)
            ctk.CTkLabel(mc, text="💡  Focus your practice on these areas!",
                         font=FONT_BODY, text_color=PAL["cyan"]).pack(
                anchor="w", padx=14, pady=(4,12))

    # ════════════════════════════════════════════════════════
    #  PAGE: VOCABULARY FLASHCARDS
    # ════════════════════════════════════════════════════════
    def _build_flashcards_page(self) -> ctk.CTkFrame:
        page = ctk.CTkFrame(self._main, fg_color=PAL["bg"])
        ctk.CTkLabel(page, text="📚  Vocabulary Flashcards",
                     font=FONT_TITLE, text_color=PAL["text"]).pack(
            anchor="w", padx=24, pady=(20,8))
        ctk.CTkLabel(page,
                     text="Guess a more sophisticated alternative for the word shown.",
                     font=FONT_BODY, text_color=PAL["muted"]).pack(anchor="w", padx=24)

        # card display
        self._flash_card = ctk.CTkFrame(page, fg_color=PAL["card"],
                                         corner_radius=16, height=120)
        self._flash_card.pack(fill="x", padx=24, pady=16)
        self._flash_card.pack_propagate(False)
        self._flash_word = ctk.CTkLabel(
            self._flash_card, text="Press  ▶ Start",
            font=("Segoe UI", 28, "bold"), text_color=PAL["yellow"])
        self._flash_word.place(relx=0.5, rely=0.5, anchor="center")

        # answer row
        ans_row = ctk.CTkFrame(page, fg_color="transparent")
        ans_row.pack(fill="x", padx=24, pady=(0,10))
        self._flash_ans = ctk.CTkEntry(ans_row,
                                        placeholder_text="Better word?",
                                        font=FONT_MONO,
                                        fg_color=PAL["card"],
                                        border_color=PAL["border"],
                                        width=280)
        self._flash_ans.pack(side="left", padx=(0,10))
        self._flash_ans.bind("<Return>", lambda e: self._submit_flash())
        ctk.CTkButton(ans_row, text="✔ Submit", width=90,
                      fg_color=PAL["green"], hover_color="#16a34a",
                      command=self._submit_flash).pack(side="left")
        ctk.CTkButton(ans_row, text="▶ Start / Next", width=120,
                      fg_color=PAL["accent"], hover_color="#2563eb",
                      command=self._next_flash).pack(side="left", padx=8)

        self._flash_fb   = ctk.CTkLabel(page, text="", font=FONT_BODY,
                                         text_color=PAL["text"])
        self._flash_fb.pack(anchor="w", padx=24)
        self._flash_hint = ctk.CTkLabel(page, text="", font=FONT_BODY,
                                         text_color=PAL["cyan"])
        self._flash_hint.pack(anchor="w", padx=24, pady=(2,8))
        self._flash_sc   = ctk.CTkLabel(page, text="Score: —",
                                         font=("Segoe UI",12,"bold"),
                                         text_color=PAL["muted"])
        self._flash_sc.pack(anchor="w", padx=24)
        return page

    def _next_flash(self):
        if not self._flash_pool or self._flash_idx >= len(self._flash_pool):
            self._flash_pool = random.sample(list(VOCAB_UPGRADES.items()),
                                              len(VOCAB_UPGRADES))
            self._flash_idx   = 0
            self._flash_score = [0, 0]
        word, _ = self._flash_pool[self._flash_idx]
        self._flash_word.configure(text=word)
        self._flash_ans.delete(0, "end")
        self._flash_fb.configure(text="")
        self._flash_hint.configure(text="")

    def _submit_flash(self):
        if not self._flash_pool or self._flash_idx >= len(self._flash_pool):
            return
        word, alts = self._flash_pool[self._flash_idx]
        user = self._flash_ans.get().strip().lower()
        if user in [a.lower() for a in alts]:
            self._flash_fb.configure(text="✅  Correct!", text_color=PAL["green"])
            self._flash_score[0] += 1
        else:
            self._flash_fb.configure(text="❌  Not quite.", text_color=PAL["red"])
        self._flash_hint.configure(
            text=f"Examples: {', '.join(alts)}")
        self._flash_score[1] += 1
        c, t = self._flash_score
        pct = round(c/max(t,1)*100)
        self._flash_sc.configure(
            text=f"Score: {c}/{t}  ({pct}%)",
            text_color=PAL["green"] if pct>=70 else (PAL["yellow"] if pct>=40 else PAL["red"]))
        self._flash_idx += 1

    # ════════════════════════════════════════════════════════
    #  PAGE: HISTORY
    # ════════════════════════════════════════════════════════
    def _build_history_page(self) -> ctk.CTkFrame:
        page = ctk.CTkFrame(self._main, fg_color=PAL["bg"])

        hrow = ctk.CTkFrame(page, fg_color="transparent")
        hrow.pack(fill="x", padx=24, pady=(20,8))
        ctk.CTkLabel(hrow, text="📋  Session History",
                     font=FONT_TITLE, text_color=PAL["text"]).pack(side="left")
        ctk.CTkButton(hrow, text="🗑 Clear History", width=120,
                      fg_color=PAL["card"], hover_color=PAL["red"],
                      command=self._clear_history).pack(side="right")
        ctk.CTkButton(hrow, text="📤 Export", width=90,
                      fg_color=PAL["accent2"], hover_color="#5b21b6",
                      command=self._export_session).pack(side="right", padx=8)

        # search / filter
        frow = ctk.CTkFrame(page, fg_color="transparent")
        frow.pack(fill="x", padx=24, pady=(0,10))
        self._hist_search = ctk.CTkEntry(frow,
                                          placeholder_text="🔍 Search history…",
                                          font=FONT_BODY,
                                          fg_color=PAL["card"],
                                          border_color=PAL["border"],
                                          width=300)
        self._hist_search.pack(side="left")
        self._hist_search.bind("<KeyRelease>", lambda e: self._refresh_history())
        ctk.CTkButton(frow, text="🔄 Refresh", width=90,
                      fg_color=PAL["card"], hover_color=PAL["hover"],
                      command=self._refresh_history).pack(side="left", padx=8)

        # table header
        cols = ("Date", "Score", "Errors", "Original Sentence", "Corrected")
        self._hist_table = ctk.CTkScrollableFrame(page, fg_color=PAL["bg"])
        self._hist_table.pack(fill="both", expand=True, padx=16, pady=4)

        hdr = ctk.CTkFrame(self._hist_table, fg_color=PAL["sidebar"],
                            corner_radius=6)
        hdr.pack(fill="x", pady=(0,4))
        WIDTHS = [90, 70, 60, 340, 300]
        for col, w in zip(cols, WIDTHS):
            ctk.CTkLabel(hdr, text=col, font=("Segoe UI",10,"bold"),
                         text_color=PAL["accent"],
                         width=w, anchor="w").pack(side="left", padx=6, pady=6)

        self._hist_rows_frame = ctk.CTkFrame(self._hist_table,
                                              fg_color="transparent")
        self._hist_rows_frame.pack(fill="x")
        return page

    def _refresh_history(self):
        for w in self._hist_rows_frame.winfo_children():
            w.destroy()
        query = self._hist_search.get().strip().lower() if hasattr(self, "_hist_search") else ""
        hist  = list(reversed(progress.get("history", [])))
        WIDTHS= [90, 70, 60, 340, 300]
        for i, entry in enumerate(hist):
            if query and query not in entry["original"].lower() \
                     and query not in entry.get("corrected","").lower():
                continue
            sc   = entry["score"]
            scol = PAL["green"] if sc>=75 else (PAL["yellow"] if sc>=50 else PAL["red"])
            bg   = PAL["card"] if i%2==0 else PAL["card2"]
            row  = ctk.CTkFrame(self._hist_rows_frame, fg_color=bg,
                                corner_radius=4)
            row.pack(fill="x", pady=1)
            vals = [
                entry["date"],
                f"{sc}/100",
                str(entry["errors"]),
                entry["original"][:48] + ("…" if len(entry["original"])>48 else ""),
                entry.get("corrected","")[:46] + ("…" if len(entry.get("corrected",""))>46 else ""),
            ]
            colors = [PAL["text"], scol, PAL["red"] if entry["errors"] else PAL["green"],
                      PAL["text"], PAL["green"]]
            for val, w, col in zip(vals, WIDTHS, colors):
                ctk.CTkLabel(row, text=val, font=FONT_SMALL,
                             text_color=col, width=w, anchor="w").pack(
                    side="left", padx=6, pady=5)

    def _clear_history(self):
        if messagebox.askyesno("Clear History",
                               "Clear all session history?"):
            progress["history"].clear()
            progress["scores"].clear()
            progress["common_mistakes"].clear()
            progress["sentences_checked"]     = 0
            progress["total_errors_detected"] = 0
            save_progress(progress)
            self._refresh_history()

    # ════════════════════════════════════════════════════════
    #  EXPORT SESSION
    # ════════════════════════════════════════════════════════
    def _export_session(self):
        fp = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf"), ("Text", "*.txt")],
            title="Export Session Report",
            initialfile=f"english_session_{datetime.date.today()}.pdf",
        )
        if not fp: return
        try:
            data = dict(self._last_result)   # may be empty if no check was run
            if fp.endswith(".pdf"):
                export_to_pdf(data, fp)
            else:
                export_to_txt(data, fp)
            messagebox.showinfo("Exported ✅",
                                f"Session report saved to:\n{fp}")
        except Exception as e:
            messagebox.showerror("Export Error", str(e))


# ═════════════════════════════════════════════════════════════
#  ENTRY POINT
# ═════════════════════════════════════════════════════════════
def main():
    app = App()
    app.mainloop()
    save_progress(progress)

if __name__ == "__main__":
    main()
