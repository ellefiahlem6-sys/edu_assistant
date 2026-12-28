import base64
import functools
import hashlib
import hmac
import html
import io
import json
import logging
import math
import os
import re
import secrets
import smtplib
import sqlite3
import urllib.error
import urllib.request
import uuid
from email.message import EmailMessage
from email.utils import formataddr
from datetime import datetime, timedelta
from typing import Literal, Optional

import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Mm, Pt
from openai import OpenAI
from pydantic import BaseModel

from programmes import lesson_program, subject_taught
from lang_titles import (
    is_generic_axis, localize_hints, programme_title, same_title,
)

logging.basicConfig(level=logging.INFO)
log = logging.getLogger("edu-assistant")

# النموذج الرئيسي (كتابة الجذاذات والامتحانات) ونموذج الصور (قراءة الأوراق والتصحيح).
# يمكن تغييرها بدون لمس الكود: أضف OPENAI_MODEL و OPENAI_VISION_MODEL و OPENAI_IMAGE_MODEL في Secrets على Streamlit.
DEFAULT_MODEL = "gpt-6.1-sol"
DEFAULT_VISION_MODEL = "gpt-6.1-terra"
DEFAULT_IMAGE_MODEL = "gpt-image-2.6-flare"
IMAGE_MODEL_FALLBACKS = ("gpt-image-2.6-sunburst",)
DEFAULT_IMAGE_QUALITY = "medium"
DEFAULT_IMAGE_SIZE = "1536x1024"
FALLBACK_MODEL = "gpt-4o"  # يُستعمل تلقائياً إن لم يتوفر النموذج في حسابك
DB_PATH = os.environ.get("DB_PATH", "history.db")

# ---- الحد الشهري. المجاني يبقى، والمدفوع يفتح سقفاً أعلى ----
LIMITS_ENABLED = True
LESSON_FREE = 12
EXAM_FREE = 6
PAPER_FREE = 30
LESSON_PAID = 30
EXAM_PAID = 15
PAPER_PAID = 60
GUEST_LESSON = 1
GUEST_EXAM = 1
GUEST_PAPER = 6
PHOTO_KEEP_DAYS = 14
PAY_PLANS = {
    "month": {"label": "شهر", "amount": 25, "days": 30, "millimes": 25000},
    "quarter": {"label": "ثلاثة أشهر", "amount": 69, "days": 90, "millimes": 69000},
    "year": {"label": "السنة الدراسية", "amount": 199, "days": 300, "millimes": 199000},
}
LIMIT_DAY_MSG = "بلغت حد هذا الشهر. مكتبك محفوظ. لمتابعة التحضير والتصحيح، اختر مدة الاشتراك."
GUEST_LIMIT_MSG = "جرّبت المكتب. ادخل ببريدك ليحفظ عملك وتتابع التحضير والتصحيح."
LIVE_APP_URL = "https://eduassistant-8boxaf6fetxfxaxkt6jqz6.streamlit.app"

IMG_TYPES = ["png", "jpg", "jpeg"]
DOC_TYPES = ["docx", "xlsx", "xls", "csv", "txt", "pdf", "pptx"]
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

# =====================================================================
# نماذج البيانات (Structured Outputs)
# =====================================================================
class Block(BaseModel):
    heading: str
    content: str


class LessonModel(BaseModel):
    title: str
    field: str
    lesson_blocks: list[Block]


class Slide(BaseModel):
    heading: str
    bullets: list[str]


class SlideDeck(BaseModel):
    title: str
    slides: list[Slide]


class LessonTurn(BaseModel):
    reply: str
    draft: Optional[LessonModel]


class Chart(BaseModel):
    kind: Literal["bar", "line", "pie"]
    title: str
    x_label: str
    y_label: str
    labels: list[str]
    values: list[float]


class Q(BaseModel):
    text: str
    points: float
    level: Literal["معرفة", "تطبيق", "تحليل"]
    objective: str
    answer: str
    lines: int
    chart: Optional[Chart]


class Part(BaseModel):
    title: str
    questions: list[Q]


class ExamModel(BaseModel):
    title: str
    parts: list[Part]


class ExamTurn(BaseModel):
    reply: str
    draft: Optional[ExamModel]


class Mistake(BaseModel):
    description: str
    correction: str
    category: Literal["لغوي", "مفهومي", "تطبيقي", "منهجي"]


class QScore(BaseModel):
    number: str
    score: float
    max_score: float
    note: str
    uncertain: bool = False


class StudentResult(BaseModel):
    student_name: str
    transcription: str
    score: float
    max_score: float
    strengths: list[str]
    mistakes: list[Mistake]
    comment: str
    questions: list[QScore]


# <<WORD-START>>
# =====================================================================
# التسميات حسب اللغة
# =====================================================================
LABELS = {
    "العربية": {
        "ministry": "الجمهورية التونسية\nوزارة التربية", "prof": "الأستاذ(ة)", "subj": "المادة", "level_": "المستوى",
        "dur": "المدة", "date": "التاريخ", "pts": "ن", "annex": "الوثائق المرفقة", "spec": "جدول المواصفات",
        "obj": "الهدف", "level": "المستوى", "qn": "السؤال", "points": "النقاط", "key": "سلّم الإصلاح",
        "total": "المجموع", "answer": "الإصلاح", "name": "الاسم واللقب", "cls": "القسم", "mark": "العدد",
        "partw": "الجزء", "grading": "جدول التنقيط", "luck": "بالتوفيق", "topic": "الموضوع",
        "lesson": "الدرس", "field": "مدار الاهتمام",
        "school": "المعهد", "marks": "جدول النقط", "num": "ر.ت", "note": "الملاحظة",
        "avg": "المعدل", "high": "الأعلى", "low": "الأدنى",
        "secret": "وثيقة الأستاذ — لا تُسلَّم للتلميذ",
        "mark_rules": "تُقبل كل إجابة تؤدّي المعنى نفسه. النقاط من مضاعفات 0.25، ولا تُمنح العلامة كاملة إلا إذا استوفى الجواب كل العناصر.",
        "elements": "عناصر الإجابة وتوزيع النقاط",
    },
    "الفرنسية": {
        "ministry": "République Tunisienne\nMinistère de l'Éducation", "prof": "Prof", "subj": "Matière", "level_": "Niveau",
        "dur": "Durée", "date": "Date", "pts": "pts", "annex": "Annexes", "spec": "Tableau de spécifications",
        "obj": "Objectif", "level": "Niveau", "qn": "Question", "points": "Points", "key": "Corrigé et barème",
        "total": "Total", "answer": "Corrigé", "name": "Nom et prénom", "cls": "Classe", "mark": "Note",
        "partw": "Partie", "grading": "Barème", "luck": "Bon travail", "topic": "Sujet",
        "lesson": "Leçon", "field": "Centre d'intérêt",
        "school": "Établissement", "marks": "Tableau des notes", "num": "N°", "note": "Observation",
        "avg": "Moyenne", "high": "Plus haute", "low": "Plus basse",
        "secret": "Document de l'enseignant — à ne pas remettre à l'élève",
        "mark_rules": "Toute formulation équivalente est acceptée. Les points sont des multiples de 0,25. La note complète n'est donnée que si tous les éléments sont présents.",
        "elements": "Éléments de réponse et répartition des points",
    },
    "الإنجليزية": {
        "ministry": "Republic of Tunisia\nMinistry of Education", "prof": "Teacher", "subj": "Subject", "level_": "Level",
        "dur": "Duration", "date": "Date", "pts": "pts", "annex": "Annexes", "spec": "Specification table",
        "obj": "Objective", "level": "Level", "qn": "Question", "points": "Points", "key": "Answer key and marking scheme",
        "total": "Total", "answer": "Answer", "name": "Full name", "cls": "Class", "mark": "Mark",
        "partw": "Part", "grading": "Marking grid", "luck": "Good luck", "topic": "Topic",
        "lesson": "Lesson", "field": "Theme",
        "school": "School", "marks": "Mark sheet", "num": "No.", "note": "Comment",
        "avg": "Average", "high": "Highest", "low": "Lowest",
        "secret": "Teacher's copy — do not give to the student",
        "mark_rules": "Any answer that carries the same meaning is accepted. Marks are in steps of 0.25. Full marks only when every element is present.",
        "elements": "Expected elements and mark breakdown",
    },
}
DUR_FR = {"ساعة واحدة": "1h", "ساعتان": "2h", "3 ساعات": "3h", "4 ساعات": "4h"}
DUR_EN = {"ساعة واحدة": "1 hour", "ساعتان": "2 hours", "3 ساعات": "3 hours", "4 ساعات": "4 hours"}

PAGE_W = 6.6  # العرض المتاح بالبوصة (A4 بهوامش 0.8)

PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
    "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
    "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
    "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
    "sectPr", "pPrChange",
]


def _tag(el):
    return el.tag.split("}")[1]


def ppr_insert(pPr, el):
    """يُدخل عنصراً في pPr في موضعه الصحيح حسب مخطط Word."""
    idx = PPR_ORDER.index(_tag(el))
    for child in pPr:
        name = _tag(child)
        if name in PPR_ORDER and PPR_ORDER.index(name) > idx:
            child.addprevious(el)
            return
    pPr.append(el)


def style_run(run, lang, size=12, bold=False):
    rtl = lang == "العربية"
    font = "Arial" if rtl else "Times New Roman"
    code = {"العربية": "ar-TN", "الفرنسية": "fr-FR"}.get(lang, "en-US")
    bold = bold or bool(run.font.bold)
    run.font.name = font
    run.font.size = Pt(size)
    if bold:
        run.font.bold = True
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rFonts.set(qn(attr), font)
    if rtl:
        run.font.rtl = True
        if bold:
            run.font.cs_bold = True
        szCs = OxmlElement("w:szCs")
        szCs.set(qn("w:val"), str(int(size * 2)))
        rPr.find(qn("w:sz")).addnext(szCs)
    noproof = OxmlElement("w:noProof")
    rPr.find(qn("w:sz")).addprevious(noproof)
    le = OxmlElement("w:lang")
    le.set(qn("w:val"), code)
    if rtl:
        le.set(qn("w:bidi"), code)
    rPr.append(le)


def fmt(p, lang, align="start", bold=False, size=12):
    """align: start (بداية السطر: يمين للعربية ويسار لغيرها) | center"""
    rtl = lang == "العربية"
    if rtl:
        ppr_insert(p._p.get_or_add_pPr(), OxmlElement("w:bidi"))
    if align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif not rtl:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for run in p.runs:
        style_run(run, lang, size, bold)


_DIGIT_MAP = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def western_digits(value):
    if value is None:
        return ""
    return str(value).translate(_DIGIT_MAP)


def add_par(doc, text, lang, align="start", bold=False, size=12, after=None):
    p = doc.add_paragraph()
    p.add_run(western_digits(text))
    fmt(p, lang, align, bold, size)
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    return p


def spacer(doc, pts=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = Pt(pts)
    return p


def dotted_line(doc):
    """سطر منقّط بعرض الصفحة (tab بنقاط قائدة) يظهر مستقلاً مهما تكرر."""
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = Pt(22)
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "right")
    tab.set(qn("w:leader"), "dot")
    tab.set(qn("w:pos"), str(int(PAGE_W * 1440) - 20))
    tabs.append(tab)
    ppr_insert(p._p.get_or_add_pPr(), tabs)
    p.add_run("\t")
    return p


def rtl_table(t):
    tblPr = t._tbl.tblPr
    el = OxmlElement("w:bidiVisual")
    anchor = tblPr.find(qn("w:tblW"))
    if anchor is not None:
        anchor.addprevious(el)
    else:
        tblPr.append(el)


def make_table(doc, rows, widths, lang, grid=True):
    t = doc.add_table(rows=rows, cols=len(widths))
    if grid:
        t.style = "Table Grid"
    t.autofit = False
    if lang == "العربية":
        rtl_table(t)
    for i, w in enumerate(widths):
        t.columns[i].width = Inches(w)
    for r in t.rows:
        for i, w in enumerate(widths):
            r.cells[i].width = Inches(w)
    return t


ACCENT_COLORS = {"أزرق": ("1F4E79", "DCE9F5"), "أخضر": ("2E6B3A", "DDEFE0"), "بنفسجي": ("5B3A8C", "E8E0F3"),
                 "برتقالي": ("B35C00", "FBE8D0"), "أحمر": ("9B2C2C", "F6DCDC"), "رمادي": ("404040", "E7E6E6"),
                 "كحلي": ("1A2744", "E4E8F0"), "عنابي": ("8E1B2C", "F6E4E7"), "تركواز": ("0F6E6B", "DDF3F2"),
                 "ذهبي": ("8A6A12", "F8F1D8"), "بني": ("6B4226", "F3E8DF"), "وردي": ("9D174D", "FCE7F0")}
DOC_DESIGNS = {
    "كلاسيكي للطباعة": {"accent": None, "border": "single", "sz": "8"},
    "رسمي مؤطر": {"accent": None, "border": "double", "sz": "12"},
    "أزرق مدرسي": {"accent": "أزرق", "border": "single", "sz": "12"},
    "أخضر هادئ": {"accent": "أخضر", "border": "single", "sz": "12"},
    "كحلي رسمي": {"accent": "كحلي", "border": "double", "sz": "12"},
    "عنابي": {"accent": "عنابي", "border": "single", "sz": "12"},
    "تركواز": {"accent": "تركواز", "border": "single", "sz": "10"},
    "بنفسجي": {"accent": "بنفسجي", "border": "single", "sz": "12"},
    "برتقالي دافئ": {"accent": "برتقالي", "border": "single", "sz": "10"},
    "ذهبي خفيف": {"accent": "ذهبي", "border": "double", "sz": "10"},
    "رمادي هادئ": {"accent": "رمادي", "border": "single", "sz": "8"},
    "بني دافئ": {"accent": "بني", "border": "single", "sz": "10"},
    "وردي هادئ": {"accent": "وردي", "border": "single", "sz": "10"},
    "بلا إطار": {"accent": None, "border": "none", "sz": "0"},
}
ACCENT = {"name": None, "border": "double", "sz": "12"}


def set_accent(name):
    ACCENT["name"] = name if name in ACCENT_COLORS else None


def apply_design():
    name = st.session_state.get("pf_doc_design") or "رسمي مؤطر"
    design = DOC_DESIGNS.get(name, DOC_DESIGNS["رسمي مؤطر"])
    ACCENT["name"] = design["accent"]
    ACCENT["border"] = design["border"]
    ACCENT["sz"] = design["sz"]


def shade(cell, fill="E7E6E6"):
    if ACCENT["name"] and fill in ("E7E6E6", "F2F2F2"):
        fill = ACCENT_COLORS[ACCENT["name"]][1]
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def cell_text(cell, text, lang, size=11, bold=False, align="center", valign=True):
    p = cell.paragraphs[0]
    p.add_run(western_digits(text))
    fmt(p, lang, align, bold, size)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    if valign:
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


_SEP_RE = re.compile(r"^\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$")


def _inline(p, text):
    """يدعم **عريض** فقط (لا يلمس علامة * في العمليات الحسابية)."""
    for part in re.split(r"(\*\*[^*]+\*\*)", text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            p.add_run(part[2:-2]).bold = True
        else:
            p.add_run(part)


def _md_table(container, rows, lang, width):
    cols = max(len(r) for r in rows)
    t = container.add_table(len(rows), cols)
    t.style = "Table Grid"
    if lang == "العربية":
        rtl_table(t)
    for j in range(cols):
        t.columns[j].width = Inches(width / cols)
    for i, row in enumerate(rows):
        for j in range(cols):
            cell = t.cell(i, j)
            cell.width = Inches(width / cols)
            if i == 0:
                shade(cell, "F2F2F2")
            p = cell.paragraphs[0]
            _inline(p, row[j] if j < len(row) else "")
            fmt(p, lang, "center", i == 0, 10.5)


def add_markdown(container, text, lang, size=12, width=PAGE_W, align="start"):
    """يكتب نص Markdown (جداول، **عريض**، عناوين #، قوائم -) داخل مستند أو خلية Word."""
    if not text or not str(text).strip():
        return
    is_cell = hasattr(container, "_tc")
    first = container.paragraphs[0] if is_cell and not container.paragraphs[0].runs else None

    def new_par():
        nonlocal first
        if first is not None:
            p, first = first, None
            return p
        return container.add_paragraph()

    lines = str(text).replace("\r", "").split("\n")
    i, last_table = 0, False
    while i < len(lines):
        line = lines[i].strip()
        if line.startswith("|") and line.count("|") >= 2:
            block = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                block.append(lines[i].strip())
                i += 1
            rows = [[c.strip() for c in b.strip("|").split("|")] for b in block if not _SEP_RE.match(b)]
            if rows:
                _md_table(container, rows, lang, width)
                last_table = True
            continue
        i += 1
        if not line:
            continue
        last_table = False
        bold, sz = False, size
        h = re.match(r"^#{1,6}\s+(.*)$", line)
        if h:
            line, bold, sz = h.group(1), True, size + 1
        else:
            b = re.match(r"^[-*•]\s+(.*)$", line)
            if b:
                line = "• " + b.group(1)
        p = new_par()
        _inline(p, line)
        fmt(p, lang, align, bold, sz)
        p.paragraph_format.space_after = Pt(3)
    if first is not None:
        first.paragraph_format.line_spacing = Pt(2)
    if is_cell and last_table:
        container.add_paragraph().paragraph_format.line_spacing = Pt(2)


def add_figure(container, png, width_in):
    p = container.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(io.BytesIO(png), width=Inches(width_in))


@functools.lru_cache(maxsize=64)
def _chart_cached(key, lang):
    from matplotlib.figure import Figure

    ch = json.loads(key)
    rtl = lang == "العربية"

    def sh(t):
        t = str(t or "")
        if rtl:
            try:
                import arabic_reshaper
                from bidi.algorithm import get_display

                return get_display(arabic_reshaper.reshape(t))
            except Exception:
                return t
        return t

    labels = [sh(x) for x in ch.get("labels", [])]
    vals = [float(v) for v in ch.get("values", [])]
    n = min(len(labels), len(vals))
    if n == 0:
        return None
    labels, vals = labels[:n], vals[:n]
    fig = Figure(figsize=(5.4, 3.1))
    ax = fig.subplots()
    kind = ch.get("kind")
    if kind == "pie":
        ax.pie([abs(v) for v in vals], labels=labels, autopct="%1.0f%%", startangle=90)
        ax.axis("equal")
    elif kind == "line":
        ax.plot(labels, vals, marker="o", color="#2F5597")
        ax.grid(True, alpha=0.3)
    else:
        ax.bar(labels, vals, color="#4472C4")
        ax.grid(axis="y", alpha=0.3)
    if kind != "pie":
        ax.set_xlabel(sh(ch.get("x_label")))
        ax.set_ylabel(sh(ch.get("y_label")))
    ax.set_title(sh(ch.get("title")), fontsize=11)
    fig.tight_layout()
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=160)
    return buf.getvalue()


def chart_png(ch, lang):
    if not ch:
        return None
    try:
        return _chart_cached(json.dumps(ch, sort_keys=True, ensure_ascii=False), lang)
    except Exception as e:
        log.warning("تعذر رسم المبيان: %s", e)
        return None


def add_page_border(doc):
    if ACCENT.get("border") == "none":
        return
    for section in doc.sections:
        sectPr = section._sectPr
        for old in sectPr.findall(qn("w:pgBorders")):
            sectPr.remove(old)
        pg = OxmlElement("w:pgBorders")
        pg.set(qn("w:offsetFrom"), "page")
        for name in ("top", "left", "bottom", "right"):
            b = OxmlElement(f"w:{name}")
            b.set(qn("w:val"), "single" if ACCENT.get("border") == "single" else "double")
            b.set(qn("w:sz"), str(ACCENT.get("sz") or "12"))
            b.set(qn("w:space"), "24")
            b.set(qn("w:color"), ACCENT_COLORS[ACCENT["name"]][0] if ACCENT["name"] else "000000")
            pg.append(b)
        # مخطط Word يشترط أن يأتي pgBorders بعد pgMar مباشرة
        pgMar = sectPr.find(qn("w:pgMar"))
        if pgMar is not None:
            pgMar.addnext(pg)
        else:
            sectPr.append(pg)


def new_doc():
    apply_design()
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.left_margin = s.right_margin = Inches(0.8)
    s.top_margin = s.bottom_margin = Inches(0.8)
    add_page_border(doc)
    return doc


def finish(doc):
    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio


def exam_type_for(lang, title):
    if lang == "الفرنسية":
        return (title.replace("فرض مراقبة", "Devoir de Contrôle").replace("فرض تأليفي", "Devoir de Synthèse")
                .replace("عدد", "n°"))
    if lang == "الإنجليزية":
        return title.replace("فرض مراقبة", "Control Test").replace("فرض تأليفي", "Synthesis Test").replace("عدد", "No.")
    return title


def duration_for(lang, d):
    return {"الفرنسية": DUR_FR, "الإنجليزية": DUR_EN}.get(lang, {}).get(d, d)


def exam_header(doc, lang, m, suffix=""):
    L = LABELS[lang]
    t = make_table(doc, 3, [PAGE_W / 2, PAGE_W / 2], lang)
    cell_text(t.cell(0, 0), f"{L['ministry']}\n{m['school']}", lang, 10, True)
    cell_text(t.cell(0, 1), f"{L['prof']}: {m['teacher']}\n{L['subj']}: {m['subject']}\n{L['level_']}: {m['grade']}", lang, 10, True)
    t.rows[1].cells[0].merge(t.rows[1].cells[1])
    cell_text(t.cell(1, 0), exam_type_for(lang, m["exam_title"]) + suffix, lang, 15, True)
    shade(t.cell(1, 0))
    t.rows[2].cells[0].merge(t.rows[2].cells[1])
    cell_text(t.cell(2, 0), f"{L['dur']}: {duration_for(lang, m['duration'])}   |   {L['date']}: {m['date']}", lang, 10)
    spacer(doc, 6)


def student_line(doc, lang, m):
    L = LABELS[lang]
    t = make_table(doc, 1, [3.2, 1.5, 1.9], lang)
    cell_text(t.cell(0, 0), f"{L['name']}: ..............................", lang, 11, False, "start")
    cell_text(t.cell(0, 1), f"{L['cls']}: ........", lang, 11, False, "start")
    cell_text(t.cell(0, 2), f"{L['mark']}:      / {m['total']:g}", lang, 12, True, "center")
    spacer(doc, 8)


def all_questions(exam):
    return [(p["title"], q) for p in exam["parts"] for q in p["questions"]]


def exam_total(exam):
    return round(sum(q["points"] for _, q in all_questions(exam)), 2)


def rescale_points(exam, target):
    qs = [q for _, q in all_questions(exam)]
    tot = sum(q["points"] for q in qs)
    if not qs or tot <= 0:
        return exam
    f = target / tot
    for q in qs:
        q["points"] = max(0.25, round(q["points"] * f * 4) / 4)
    diff = round(target - sum(q["points"] for q in qs), 2)
    big = max(qs, key=lambda q: q["points"])
    big["points"] = round(big["points"] + diff, 2)
    return exam


def add_images_annex(doc, lang, images):
    if not images:
        return
    doc.add_page_break()
    add_par(doc, LABELS[lang]["annex"], lang, "center", True, 16)
    for img in images:
        try:
            doc.add_picture(io.BytesIO(img), width=Inches(5.5))
            doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
        except Exception as e:
            log.warning("تعذر إدراج صورة في الملحق: %s", e)


def create_exam_doc(exam, lang, m, images=None, suffix=""):
    L = LABELS[lang]
    doc = new_doc()
    exam_header(doc, lang, m, suffix)
    student_line(doc, lang, m)
    if exam.get("title"):
        add_par(doc, f"{L['topic']}: {exam['title']}", lang, "center", True, 12, after=6)

    n = 0
    part_totals = []
    for i, part in enumerate(exam["parts"], 1):
        ptot = round(sum(q["points"] for q in part["questions"]), 2)
        part_totals.append((i, ptot))
        ht = make_table(doc, 1, [PAGE_W], lang)
        shade(ht.cell(0, 0))
        cell_text(ht.cell(0, 0), f"{part['title']}   ({ptot:g} {L['pts']})", lang, 13, True, "start")
        spacer(doc, 6)
        for q in part["questions"]:
            n += 1
            t = make_table(doc, 1, [0.45, PAGE_W - 1.25, 0.8], lang)
            cell_text(t.cell(0, 0), str(n), lang, 12, True)
            shade(t.cell(0, 0), "F2F2F2")
            qcell = t.cell(0, 1)
            add_markdown(qcell, q["text"], lang, 12, width=PAGE_W - 1.45)
            png = chart_png(q.get("chart"), lang)
            if png:
                add_figure(qcell, png, 4.4)
            else:
                qcell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cell_text(t.cell(0, 2), f"{q['points']:g} {L['pts']}", lang, 11, True)
            lines = max(0, min(int(q.get("lines", 0)), 14))
            if lines:
                spacer(doc, 4)
                for _ in range(lines):
                    dotted_line(doc)
            spacer(doc, 10)

    # جدول التنقيط
    if part_totals:
        add_par(doc, L["grading"], lang, "center", True, 12, after=4)
        cols = len(part_totals) + 1
        w = PAGE_W / cols
        t = make_table(doc, 2, [w] * cols, lang)
        for j, (i, ptot) in enumerate(part_totals):
            cell_text(t.cell(0, j), f"{L['partw']} {i}", lang, 10, True)
            shade(t.cell(0, j), "F2F2F2")
            cell_text(t.cell(1, j), f"      / {ptot:g}", lang, 10)
        cell_text(t.cell(0, cols - 1), L["total"], lang, 10, True)
        shade(t.cell(0, cols - 1), "D9D9D9")
        cell_text(t.cell(1, cols - 1), f"      / {exam_total(exam):g}", lang, 10, True)
    spacer(doc, 8)
    add_par(doc, L["luck"], lang, "center", True, 12)
    add_images_annex(doc, lang, images)
    return finish(doc)


def create_answer_key_doc(exam, lang, m):
    L = LABELS[lang]
    doc = new_doc()
    exam_header(doc, lang, m, f" — {L['key']}")

    add_par(doc, L["spec"], lang, "center", True, 12, after=4)
    t = make_table(doc, 1, [0.9, PAGE_W - 3.3, 1.4, 1.0], lang)
    for i, name in enumerate([L["qn"], L["obj"], L["level"], L["points"]]):
        cell_text(t.rows[0].cells[i], name, lang, 10, True)
        shade(t.rows[0].cells[i], "F2F2F2")
    for n, (_, q) in enumerate(all_questions(exam), 1):
        cells = t.add_row().cells
        for i, w in enumerate([0.9, PAGE_W - 3.3, 1.4, 1.0]):
            cells[i].width = Inches(w)
        cell_text(cells[0], str(n), lang, 10)
        cell_text(cells[1], q["objective"], lang, 10, False, "start")
        cell_text(cells[2], q["level"], lang, 10)
        cell_text(cells[3], f"{q['points']:g}", lang, 10)
    spacer(doc, 10)

    add_par(doc, L["secret"], lang, "center", True, 12, after=2)
    add_par(doc, L["mark_rules"], lang, "center", False, 10, after=8)

    n = 0
    for part in exam["parts"]:
        ptot = round(sum(q["points"] for q in part["questions"]), 2)
        ht = make_table(doc, 1, [PAGE_W], lang)
        shade(ht.cell(0, 0))
        cell_text(ht.cell(0, 0), f"{part['title']}   ({ptot:g} {L['pts']})", lang, 12, True, "start")
        spacer(doc, 6)
        for q in part["questions"]:
            n += 1
            box = make_table(doc, 2, [PAGE_W - 1.15, 1.15], lang)
            add_markdown(box.cell(0, 0), f"**{n}.** {q['text']}", lang, 11, width=PAGE_W - 1.4)
            png = chart_png(q.get("chart"), lang)
            if png:
                add_figure(box.cell(0, 0), png, 4.0)
            cell_text(box.cell(0, 1), f"{q['points']:g}\n{L['pts']}", lang, 12, True)
            shade(box.cell(0, 1), "F2F2F2")
            box.rows[1].cells[0].merge(box.rows[1].cells[1])
            shade(box.cell(1, 0), "F7F1E8")
            add_markdown(
                box.cell(1, 0),
                f"**{L['elements']}**\n\n{q.get('answer') or '—'}",
                lang, 11, width=PAGE_W - 0.35,
            )
            spacer(doc, 8)
    add_par(doc, f"{L['total']}: {exam_total(exam):g}", lang, "center", True, 13)
    return finish(doc)


def create_lesson_doc(data, lang, m, images=None):
    L = LABELS[lang]
    doc = new_doc()
    t = make_table(doc, 2, [PAGE_W / 2, PAGE_W / 2], lang)
    cell_text(t.cell(0, 0), f"{L['ministry']}\n{m['school']}", lang, 10, True)
    cell_text(t.cell(0, 1), f"{L['prof']}: {m['teacher']}\n{L['subj']}: {m['subject']}\n{L['level_']}: {m['grade']}", lang, 10, True)
    cell_text(t.cell(1, 0), f"{L['field']}: {data.get('field', '')}", lang, 11, True)
    cell_text(t.cell(1, 1), f"{L['lesson']}: {data.get('title', '')}", lang, 11, True)
    spacer(doc, 10)
    draw_png = approved_drawing_png(data)
    if draw_png:
        add_par(doc, "رسم الحصة" if lang == "العربية" else ("Schéma de la leçon" if lang == "الفرنسية" else "Lesson drawing"), lang, "center", True, 13, after=6)
        doc.add_picture(io.BytesIO(draw_png), width=Inches(5.6))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
        spacer(doc, 8)
    for block in data.get("lesson_blocks", []):
        ht = make_table(doc, 1, [PAGE_W], lang)
        shade(ht.cell(0, 0), "F2F2F2")
        cell_text(ht.cell(0, 0), block["heading"], lang, 13, True, "start")
        add_markdown(doc, block["content"], lang, 12)
        spacer(doc, 8)
    add_images_annex(doc, lang, images)
    return finish(doc)



def create_grades_doc(rows, lang, m, class_name="", date_txt="", title="", show_note=False, stats=True):
    """rows: list of dicts {name, score, max, comment}. جدول مؤطر بسيط جاهز للطباعة."""
    L = LABELS[lang]
    doc = new_doc()
    add_par(doc, title or L["marks"], lang, "center", True, 16, after=6)
    info = [x for x in (
        f"{L['school']}: {m['school']}" if m.get("school") else "",
        f"{L['prof']}: {m['teacher']}" if m.get("teacher") else "",
        f"{L['subj']}: {m['subject']}", f"{L['level_']}: {m['grade']}",
        f"{L['cls']}: {class_name}" if class_name else "",
        f"{L['date']}: {date_txt}" if date_txt else "") if x]
    add_par(doc, "   |   ".join(info), lang, "center", False, 11, after=8)
    heads = [L["num"], L["name"], L["mark"]] + ([L["note"]] if show_note else [])
    widths = ([0.6, 3.0, 1.2, 1.8] if show_note else [0.7, 4.3, 1.6])
    t = make_table(doc, len(rows) + 1, widths, lang)
    for i, h in enumerate(heads):
        cell_text(t.rows[0].cells[i], h, lang, 11, True)
        shade(t.rows[0].cells[i])
    for n, r in enumerate(rows, 1):
        sc = r.get("score")
        mark = "" if sc in (None, "") else f"{sc:g}/{r['max']:g}"
        vals = [str(n), r.get("name", ""), mark] + ([r.get("comment", "")] if show_note else [])
        for i, v in enumerate(vals):
            cell_text(t.rows[n].cells[i], v, lang, 10, False, "start" if i == 3 else "center")
    if stats:
        sc20 = [r["score"] / r["max"] * 20 for r in rows if r.get("score") not in (None, "") and r.get("max")]
        if sc20:
            spacer(doc, 8)
            add_par(doc, f"{L['avg']} /20: {sum(sc20) / len(sc20):.2f}   |   {L['high']}: {max(sc20):.2f}   |   {L['low']}: {min(sc20):.2f}", lang, "center", True, 11)
    return finish(doc)


def create_class_report_doc(results, lang, m, class_name="", exam_title="", date_txt=""):
    """تقرير القسم: صفحة ملخص ثم صفحة لكل تلميذ (العلامة، الأخطاء، الملاحظة)."""
    doc = new_doc()

    def head(title):
        add_par(doc, title, lang, "center", True, 15, after=4)
        L = LABELS[lang]
        info = [x for x in (
            f"{L['school']}: {m['school']}" if m.get("school") else "",
            f"{L['prof']}: {m['teacher']}" if m.get("teacher") else "",
            f"{L['subj']}: {m['subject']}", f"{L['level_']}: {m['grade']}",
            f"{L['cls']}: {class_name}" if class_name else "",
            f"{L['topic']}: {exam_title}" if exam_title else "",
            f"{L['date']}: {date_txt}" if date_txt else "") if x]
        add_par(doc, "   |   ".join(info), lang, "center", False, 10, after=8)

    head("نتائج القسم")
    widths = [0.55, 2.1, 0.85, 0.75, 2.35]
    t = make_table(doc, len(results) + 1, widths, lang)
    for i, h in enumerate(["ر.ت", "الاسم واللقب", "العلامة", "/20", "الملاحظة"]):
        cell_text(t.rows[0].cells[i], h, lang, 11, True)
        shade(t.rows[0].cells[i])
    for n, r in enumerate(results, 1):
        n20 = f"{r['score'] / r['max_score'] * 20:.2f}" if r["max_score"] else ""
        vals = [str(n), r["student_name"], f"{r['score']:g}/{r['max_score']:g}", n20, r["comment"]]
        for i, v in enumerate(vals):
            cell_text(t.rows[n].cells[i], v, lang, 10, False, "start" if i == 4 else "center")
    sc = [r["score"] / r["max_score"] * 20 for r in results if r["max_score"]]
    if sc:
        spacer(doc, 8)
        add_par(doc, f"المعدل /20: {sum(sc) / len(sc):.2f}   |   الأعلى: {max(sc):.2f}   |   الأدنى: {min(sc):.2f}", lang, "center", True, 11)

    for r in results:
        doc.add_page_break()
        head(f"ورقة التلميذ(ة): {r['student_name']}")
        add_par(doc, f"العلامة: {r['score']:g} / {r['max_score']:g}", lang, "start", True, 14, after=6)
        if r.get("strengths"):
            add_par(doc, "نقاط القوة", lang, "start", True, 12, after=2)
            for x in r["strengths"]:
                add_par(doc, "• " + x, lang, "start", False, 11, after=1)
        if r.get("questions"):
            spacer(doc, 4)
            add_par(doc, "العلامة حسب الأسئلة", lang, "start", True, 12, after=2)
            qt = make_table(doc, len(r["questions"]) + 1, [0.9, 1.0, 1.0, 3.7], lang)
            for i, h in enumerate(["السؤال", "العلامة", "من", "ملاحظة"]):
                cell_text(qt.rows[0].cells[i], h, lang, 10, True)
                shade(qt.rows[0].cells[i])
            for k, q in enumerate(r["questions"], 1):
                note = q.get("note") or ""
                if q.get("uncertain"):
                    note = (note + " — غير مؤكد").strip(" —")
                for i, v in enumerate([str(q["number"]), f"{q['score']:g}", f"{q['max_score']:g}", note]):
                    cell_text(qt.rows[k].cells[i], v, lang, 10, False, "start" if i == 3 else "center")
        if r.get("mistakes"):
            spacer(doc, 4)
            add_par(doc, "الأخطاء والتصويب", lang, "start", True, 12, after=2)
            for mk in r["mistakes"]:
                add_par(doc, f"• ({mk['category']}) {mk['description']}", lang, "start", False, 11, after=0)
                add_par(doc, f"   التصويب: {mk['correction']}", lang, "start", False, 11, after=3)
        spacer(doc, 4)
        add_par(doc, "ملاحظة الأستاذ: " + r["comment"], lang, "start", False, 11)
    return finish(doc)


def _soffice_exe():
    import shutil
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    for path in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ):
        if os.path.isfile(path):
            return path
    return None


def _word_installed():
    if os.name != "nt":
        return False
    return any(os.path.isfile(path) for path in (
        r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE",
    ))


def _pdf_via_word(src, dst):
    """يحوّل ملفاً عبر Word على ويندوز. يغلق Word فقط إن كنّا نحن من فتحناه."""
    import subprocess
    script = r"""
$ErrorActionPreference = 'Stop'
$src = $env:EDU_DOCX
$dst = $env:EDU_PDF
$word = $null
$doc = $null
$openedHere = $false
try {
  $word = New-Object -ComObject Word.Application
  $word.Visible = $false
  $word.DisplayAlerts = 0
  $doc = $word.Documents.Open($src)
  $doc.SaveAs([ref]$dst, [ref]17)
  $doc.Close($false)
  $doc = $null
} finally {
  if ($doc) { try { $doc.Close($false) } catch {} }
  if ($word -and $word.Documents.Count -eq 0) { try { $word.Quit() } catch {} }
}
"""
    env = os.environ.copy()
    env["EDU_DOCX"] = src
    env["EDU_PDF"] = dst
    subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script],
        check=False, timeout=120, capture_output=True, env=env,
    )
    return os.path.isfile(dst) and os.path.getsize(dst) > 0


def docx_to_pdf(data):
    """يحوّل Word إلى PDF عبر LibreOffice، أو عبر Word على ويندوز إن لزم."""
    import subprocess, tempfile
    try:
        with tempfile.TemporaryDirectory() as d:
            src = os.path.join(d, "r.docx")
            dst = os.path.join(d, "r.pdf")
            with open(src, "wb") as f:
                f.write(data)
            exe = _soffice_exe()
            if exe:
                subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", d, src],
                               check=True, timeout=120, capture_output=True)
            elif _word_installed():
                if not _pdf_via_word(src, dst):
                    return None
            else:
                return None
            if not os.path.isfile(dst):
                return None
            with open(dst, "rb") as f:
                return f.read()
    except Exception:
        log.exception("pdf convert")
        return None


def paper_pdf(data, key):
    digest = hashlib.md5(data).hexdigest()
    slot = f"_pdf_cache_{key}"
    hit = st.session_state.get(slot)
    if isinstance(hit, tuple) and hit[0] == digest:
        return hit[1]
    pdf = docx_to_pdf(data)
    st.session_state[slot] = (digest, pdf)
    return pdf


def download_pair(docx_data, stem, key, word_label="⬇️ Word", pdf_label="📕 PDF", primary=False):
    def _paper_saved():
        if key == "lesson":
            mark_first_paper()

    c1, c2 = st.columns(2)
    c1.download_button(word_label, docx_data, f"{stem}.docx", DOCX_MIME,
                       type="primary" if primary else "secondary", use_container_width=True,
                       key=f"dl_docx_{key}", on_click=_paper_saved)
    pdf = paper_pdf(docx_data, key)
    if pdf:
        c2.download_button(pdf_label, pdf, f"{stem}.pdf", "application/pdf",
                           use_container_width=True, key=f"dl_pdf_{key}", on_click=_paper_saved)
    else:
        c2.button(pdf_label, disabled=True, use_container_width=True, key=f"dl_pdf_na_{key}",
                  help="تعذّر تجهيز PDF الآن. حمّل Word ثم احفظه PDF من Word.")

# <<WORD-END>>

# =====================================================================
# قاعدة البيانات والحسابات
# =====================================================================
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def database_url():
    try:
        if "DATABASE_URL" in st.secrets:
            return str(st.secrets["DATABASE_URL"]).strip()
    except Exception:
        pass
    return os.environ.get("DATABASE_URL", "").strip()


def _pg_sql(sql):
    """يترجم أوامر SQLite المستعملة إلى PostgreSQL."""
    sql = sql.replace("INTEGER PRIMARY KEY AUTOINCREMENT", "SERIAL PRIMARY KEY").replace("BLOB", "BYTEA")
    sql = sql.replace("chat_type TEXT)", "chat_type TEXT, seq BIGSERIAL)")
    sql = sql.replace("ORDER BY rowid DESC", "ORDER BY seq DESC")
    if sql.startswith("INSERT OR REPLACE INTO drafts"):
        sql = ("INSERT INTO drafts VALUES (?,?,?) ON CONFLICT (chat_id) DO UPDATE "
               "SET kind=EXCLUDED.kind, data=EXCLUDED.data")
    if sql.startswith("INSERT OR REPLACE INTO grade_sets"):
        sql = ("INSERT INTO grade_sets VALUES (?,?) ON CONFLICT (owner) DO UPDATE SET data=EXCLUDED.data")
    return sql.replace("?", "%s")


class PgConn:
    """غلاف رفيع يجعل اتصال PostgreSQL يتصرف كاتصال sqlite المستعمل في التطبيق."""

    def __init__(self, url):
        import psycopg2
        self.c = psycopg2.connect(url, connect_timeout=10)

    def execute(self, sql, params=()):
        cur = self.c.cursor()
        cur.execute(_pg_sql(sql), params)
        return cur

    def cursor(self):
        return self

    def commit(self):
        self.c.commit()

    def close(self):
        self.c.close()


def using_pg():
    return bool(database_url())


def db():
    if using_pg():
        return PgConn(database_url())
    return sqlite3.connect(DB_PATH, timeout=30)


def init_db():
    conn = db()
    c = conn.cursor()
    c.execute("""CREATE TABLE IF NOT EXISTS chats (id TEXT PRIMARY KEY, teacher TEXT, title TEXT, timestamp TEXT, chat_type TEXT)""")
    c.execute("""CREATE TABLE IF NOT EXISTS messages (id INTEGER PRIMARY KEY AUTOINCREMENT, chat_id TEXT, role TEXT, content TEXT, image BLOB)""")
    c.execute("""CREATE TABLE IF NOT EXISTS accounts (email TEXT PRIMARY KEY, display_name TEXT, used INTEGER DEFAULT 0, created TEXT, profile TEXT)""")
    c.execute("""CREATE TABLE IF NOT EXISTS drafts (chat_id TEXT PRIMARY KEY, kind TEXT, data TEXT)""")
    c.execute("""CREATE TABLE IF NOT EXISTS grade_sets (owner TEXT PRIMARY KEY, data TEXT)""")
    c.execute("""CREATE TABLE IF NOT EXISTS sessions (token TEXT PRIMARY KEY, owner TEXT, email TEXT, display TEXT, lesson_chat TEXT, exam_chat TEXT, created TEXT)""")
    c.execute("""CREATE TABLE IF NOT EXISTS events (ts TEXT, owner TEXT, kind TEXT, model TEXT, ok INTEGER, ms INTEGER, tokens INTEGER, err TEXT)""")
    c.execute("""CREATE TABLE IF NOT EXISTS login_codes (email TEXT PRIMARY KEY, code_hash TEXT, expires TEXT, attempts INTEGER, sent_at TEXT)""")
    c.execute("""CREATE TABLE IF NOT EXISTS app_meta (k TEXT PRIMARY KEY, v TEXT)""")
    c.execute("""CREATE TABLE IF NOT EXISTS payments (id TEXT PRIMARY KEY, email TEXT, plan TEXT, amount INTEGER, method TEXT, status TEXT, provider_id TEXT, created TEXT, confirmed TEXT)""")
    c.execute("""CREATE TABLE IF NOT EXISTS voices (id TEXT PRIMARY KEY, email TEXT, kind TEXT, note TEXT, named INTEGER, display_name TEXT, created TEXT, reply TEXT, replied TEXT, seen INTEGER DEFAULT 0)""")
    if not using_pg():
        try:
            c.execute("ALTER TABLE accounts ADD COLUMN profile TEXT")
        except sqlite3.OperationalError:
            pass
    for _col, _decl in (
        ("lessons_used", "INTEGER DEFAULT 0"),
        ("exams_used", "INTEGER DEFAULT 0"),
        ("papers_used", "INTEGER DEFAULT 0"),
        ("usage_month", "TEXT"),
        ("grade_class", "TEXT"),
        ("plan", "TEXT"),
        ("paid_until", "TEXT"),
    ):
        try:
            c.execute(f"ALTER TABLE accounts ADD COLUMN {_col} {_decl}")
        except Exception:
            pass
    try:
        c.execute("ALTER TABLE sessions ADD COLUMN desk TEXT")
    except Exception:
        pass
    conn.commit()
    conn.close()


def save_grade_set(owner, data):
    conn = db()
    conn.execute("INSERT OR REPLACE INTO grade_sets VALUES (?,?)", (owner, json.dumps(data, ensure_ascii=False)))
    conn.commit()
    conn.close()


def load_grade_set(owner):
    conn = db()
    row = conn.execute("SELECT data FROM grade_sets WHERE owner=?", (owner,)).fetchone()
    conn.close()
    return json.loads(row[0]) if row and row[0] else None


def get_or_create_account(email):
    conn = db()
    row = conn.execute("SELECT display_name FROM accounts WHERE email=?", (email,)).fetchone()
    if row:
        conn.close()
        return row[0]
    display = email.split("@")[0]
    conn.execute("INSERT INTO accounts (email, display_name, used, created) VALUES (?,?,0,?)",
                 (email, display, datetime.now().strftime("%d/%m/%Y")))
    conn.commit()
    conn.close()
    return display


def get_profile(email):
    conn = db()
    row = conn.execute("SELECT profile FROM accounts WHERE email=?", (email,)).fetchone()
    conn.close()
    try:
        return json.loads(row[0]) if row and row[0] else {}
    except ValueError:
        return {}


def save_profile(email, data):
    conn = db()
    conn.execute("UPDATE accounts SET profile=? WHERE email=?", (json.dumps(data, ensure_ascii=False), email))
    conn.commit()
    conn.close()


def get_used(email):
    conn = db()
    row = conn.execute("SELECT used FROM accounts WHERE email=?", (email,)).fetchone()
    conn.close()
    return row[0] if row else 0


def add_used(email, n):
    conn = db()
    conn.execute("UPDATE accounts SET used = used + ? WHERE email=?", (n, email))
    conn.commit()
    conn.close()


def ensure_chat(chat_id, owner, kind):
    conn = db()
    if not conn.execute("SELECT 1 FROM chats WHERE id=?", (chat_id,)).fetchone():
        default = "جذاذة جديدة" if kind == "lesson" else "امتحان جديد"
        conn.execute("INSERT INTO chats VALUES (?,?,?,?,?)", (chat_id, owner, default, datetime.now().strftime("%d/%m %H:%M"), kind))
        conn.commit()
    conn.close()


def maybe_set_title(chat_id, text):
    if not text:
        return
    conn = db()
    row = conn.execute("SELECT title FROM chats WHERE id=?", (chat_id,)).fetchone()
    if row and row[0] in ("جذاذة جديدة", "امتحان جديد", "درس جديد", "فرض جديد"):
        conn.execute("UPDATE chats SET title=? WHERE id=?", (text.strip().replace("\n", " ")[:35], chat_id))
        conn.commit()
    conn.close()


def save_message(chat_id, role, content, image=None):
    conn = db()
    conn.execute("INSERT INTO messages (chat_id, role, content, image) VALUES (?,?,?,?)", (chat_id, role, content, image))
    conn.commit()
    conn.close()


def load_chat_history(chat_id):
    conn = db()
    rows = conn.execute("SELECT role, content, image FROM messages WHERE chat_id=? ORDER BY id ASC", (chat_id,)).fetchall()
    conn.close()
    out = []
    for role, content, image in rows:
        # صور إضافية بلا نص تُدمج مع الرسالة السابقة
        if image is not None:
            image = bytes(image)
        if role == "user" and not content and image and out and out[-1]["role"] == "user":
            out[-1]["images"].append(image)
            continue
        image = bytes(image) if image is not None else None
        out.append({"role": role, "content": content or "", "images": [image] if image else []})
    return out


def save_draft(chat_id, kind, data):
    conn = db()
    conn.execute("INSERT OR REPLACE INTO drafts VALUES (?,?,?)", (chat_id, kind, json.dumps(data, ensure_ascii=False)))
    conn.commit()
    conn.close()


def load_draft(chat_id):
    conn = db()
    row = conn.execute("SELECT data FROM drafts WHERE chat_id=?", (chat_id,)).fetchone()
    conn.close()
    try:
        return json.loads(row[0]) if row else None
    except ValueError:
        return None


def get_all_chats(owner):
    conn = db()
    rows = conn.execute("SELECT id, title, timestamp, chat_type FROM chats WHERE teacher=? ORDER BY rowid DESC", (owner,)).fetchall()
    conn.close()
    return rows


def delete_chat(chat_id):
    conn = db()
    conn.execute("DELETE FROM messages WHERE chat_id=?", (chat_id,))
    conn.execute("DELETE FROM drafts WHERE chat_id=?", (chat_id,))
    conn.execute("DELETE FROM chats WHERE id=?", (chat_id,))
    conn.commit()
    conn.close()


def delete_account_data(email):
    conn = db()
    ids = [r[0] for r in conn.execute("SELECT id FROM chats WHERE teacher=?", (email,)).fetchall()]
    for cid in ids:
        conn.execute("DELETE FROM messages WHERE chat_id=?", (cid,))
        conn.execute("DELETE FROM drafts WHERE chat_id=?", (cid,))
    conn.execute("DELETE FROM chats WHERE teacher=?", (email,))
    conn.execute("DELETE FROM grade_sets WHERE owner=?", (email,))
    conn.execute("DELETE FROM accounts WHERE email=?", (email,))
    conn.execute("DELETE FROM sessions WHERE owner=?", (email,))
    conn.execute("DELETE FROM login_codes WHERE email=?", (email,))
    conn.execute("DELETE FROM payments WHERE email=?", (email,))
    conn.execute("DELETE FROM voices WHERE email=?", (email,))
    conn.commit()
    conn.close()


def session_create(user):
    tok = uuid.uuid4().hex + uuid.uuid4().hex[:8]
    try:
        conn = db()
        conn.execute(
            "INSERT INTO sessions (token, owner, email, display, lesson_chat, exam_chat, created, desk) VALUES (?,?,?,?,?,?,?,?)",
            (tok, user["owner"], user.get("email") or "", user.get("display") or "", "", "",
             datetime.now().isoformat(timespec="seconds"), ""),
        )
        conn.commit()
        conn.close()
    except Exception:
        log.exception("session_create")
    return tok


def session_get(tok):
    try:
        conn = db()
        row = conn.execute("SELECT owner, email, display, lesson_chat, exam_chat FROM sessions WHERE token=?", (tok,)).fetchone()
        conn.close()
        return row
    except Exception:
        log.exception("session_get")
        return None


def session_save_chats(tok, lesson, exam):
    try:
        conn = db()
        conn.execute("UPDATE sessions SET lesson_chat=?, exam_chat=? WHERE token=?", (lesson, exam, tok))
        conn.commit()
        conn.close()
    except Exception:
        log.exception("session_save_chats")


def _desk_snapshot():
    grade = st.session_state.get("prep_grade") or prof("grade")
    section = st.session_state.get("prep_section") or SECTION_NONE
    sig = f"{prof('subject')}|{grade}|{section}"
    axis = st.session_state.get(f"prep_axis_pick|{sig}")
    lesson = st.session_state.get(f"prep_lesson_pick|{sig}|{axis}") if axis else None
    return {
        "subject": prof("subject"),
        "grade": prof("grade"),
        "grades": prof("grades") if isinstance(prof("grades"), list) else [prof("grade")],
        "section": prof("section"),
        "language": prof("language"),
        "prep_grade": grade,
        "prep_duration": st.session_state.get("prep_duration"),
        "prep_section": section,
        "axis": axis,
        "lesson": lesson,
        "lesson_progress": dict(st.session_state.get("lesson_progress") or {}),
        "lesson_built": dict(st.session_state.get("_lesson_built") or {}),
        "exam_grade": st.session_state.get("exam_grade"),
        "exam_section": st.session_state.get("exam_section"),
        "exam_type": st.session_state.get("ex_type"),
        "exam_duration": st.session_state.get("ex_duration"),
        "exam_total": st.session_state.get("ex_total"),
        "name": prof("name"),
        "school": prof("school"),
        "identity_ok": bool(st.session_state.get("pf_identity_ok")),
        "language_locked": bool(st.session_state.get("pf_language_locked")),
        "grading_methods": dict(st.session_state.get("pf_grading_methods") or {}),
        "lesson_methods": dict(st.session_state.get("pf_lesson_methods") or {}),
        "exam_methods": dict(st.session_state.get("pf_exam_methods") or {}),
        "grade_view": st.session_state.get("grade_view"),
        "grade_unlocked": st.session_state.get("_grade_unlocked"),
        "barem_ok": st.session_state.get("_barem_ok"),
        "barem_text": st.session_state.get("_grade_barem_text") or st.session_state.get("barem_text") or "",
        "grade_exam_pick": st.session_state.get("grade_exam_pick"),
        "exam_files": _pack_named_files(st.session_state.get("_grade_exam_files")),
        "barem_files": _pack_named_files(st.session_state.get("_grade_barem_files")),
        "shots": {name: _pack_shot_bag(st.session_state.get(f"_shots_{name}")) for name in _SHOT_KEYS},
        "calib_bag": _pack_page_bag(st.session_state.get("calib_bag")),
        "grade_bag": _pack_page_bag(st.session_state.get("grade_bag")),
        "calib_cur": st.session_state.get("calib_cur"),
        "class_name": st.session_state.get("class_name") or "",
        "grade_rows": _json_safe(st.session_state.get("grades") or []),
        "grade_pending": _pack_pending(st.session_state.get("_grade_pending")),
        "photo_saved_at": _photo_saved_at(),
        "guide_done": bool(st.session_state.get("guide_done")),
        "guide_visits": int(st.session_state.get("guide_visits") or 0),
        "guest_draw_used": int(st.session_state.get("guest_draw_used") or 0),
    }


def open_first_guide(desk):
    done = bool((desk or {}).get("guide_done"))
    visits = int((desk or {}).get("guide_visits") or 0)
    st.session_state.guide_done = done
    st.session_state.guide_visits = visits
    if done or visits >= 2:
        st.session_state.guide_active = False
        return
    st.session_state.guide_visits = visits + 1
    st.session_state.guide_active = True


def first_guide_on():
    return bool(st.session_state.get("guide_active")) and not st.session_state.get("guide_done")


def mark_first_paper():
    st.session_state.guide_done = True
    st.session_state.guide_active = False


def show_first_guide(text):
    if first_guide_on():
        st.markdown(f'<div class="first-guide">{html.escape(text)}</div>', unsafe_allow_html=True)


def _student_photos_present():
    pending = st.session_state.get("_grade_pending") or {}
    return bool(st.session_state.get("calib_bag") or st.session_state.get("grade_bag") or pending.get("pages"))


def _photo_saved_at():
    if not _student_photos_present():
        st.session_state.pop("photo_saved_at", None)
        return ""
    if not st.session_state.get("photo_saved_at"):
        st.session_state.photo_saved_at = datetime.now().isoformat(timespec="seconds")
    return st.session_state.photo_saved_at


def _photos_expired(saved_at):
    if not saved_at:
        return False
    try:
        saved = datetime.fromisoformat(str(saved_at))
    except ValueError:
        return False
    return (datetime.now() - saved).days >= PHOTO_KEEP_DAYS


_SHOT_KEYS = ("exam_src", "barem_src", "prep_lesson", "prep_exam", "exam_past", "chat_lesson", "chat_exam")


def _pack_named_files(items):
    packed = []
    for row in items or []:
        try:
            name, data = row[0], row[1]
        except Exception:
            continue
        if data:
            packed.append([str(name), base64.b64encode(data).decode("ascii")])
    return packed


def _unpack_named_files(items):
    out = []
    for row in items or []:
        try:
            out.append((str(row[0]), base64.b64decode(str(row[1]).encode("ascii"))))
        except Exception:
            continue
    return out


def _pack_shot_bag(bag):
    packed = []
    for item in bag or []:
        try:
            if len(item) == 3:
                sid, name, data = item
            else:
                sid, data = item
                name = "صورة.jpg"
        except Exception:
            continue
        if data:
            packed.append([str(sid), str(name), base64.b64encode(data).decode("ascii")])
    return packed


def _unpack_shot_bag(bag):
    out = []
    for row in bag or []:
        try:
            out.append((str(row[0]), str(row[1]), base64.b64decode(str(row[2]).encode("ascii"))))
        except Exception:
            continue
    return out


def _pack_page_bag(bag):
    packed = {}
    for key, slot in (bag or {}).items():
        rows = []
        for item in slot or []:
            try:
                sid, data = item[0], item[1]
            except Exception:
                continue
            if data:
                rows.append([str(sid), base64.b64encode(data).decode("ascii")])
        packed[str(key)] = rows
    return packed


def _unpack_page_bag(bag):
    out = {}
    for key, slot in (bag or {}).items():
        rows = []
        for row in slot or []:
            try:
                rows.append((str(row[0]), base64.b64decode(str(row[1]).encode("ascii"))))
            except Exception:
                continue
        try:
            out[int(key)] = rows
        except (TypeError, ValueError):
            out[key] = rows
    return out


def _pack_pending(pending):
    if not isinstance(pending, dict):
        return None
    pages = []
    for data in pending.get("pages") or []:
        if data:
            pages.append(base64.b64encode(data).decode("ascii"))
    return {"pages": pages, "result": _json_safe(pending.get("result") or {}), "ver": pending.get("ver") or 0}


def _unpack_pending(pending):
    if not isinstance(pending, dict):
        return None
    pages = []
    for text in pending.get("pages") or []:
        try:
            pages.append(base64.b64decode(str(text).encode("ascii")))
        except Exception:
            continue
    return {"pages": pages, "result": pending.get("result") or {}, "ver": pending.get("ver") or 0}


def _json_safe(value):
    try:
        return json.loads(json.dumps(value, ensure_ascii=False, default=str))
    except Exception:
        return None


def session_save_desk(tok, data):
    try:
        conn = db()
        conn.execute("UPDATE sessions SET desk=? WHERE token=?", (json.dumps(data, ensure_ascii=False), tok))
        conn.commit()
        conn.close()
    except Exception:
        log.exception("session_save_desk")


def session_load_desk(tok):
    try:
        conn = db()
        row = conn.execute("SELECT desk FROM sessions WHERE token=?", (tok,)).fetchone()
        conn.close()
        if row and row[0]:
            data = json.loads(row[0])
            return data if isinstance(data, dict) else {}
    except Exception:
        log.exception("session_load_desk")
    return {}


def session_drop(tok):
    try:
        conn = db()
        conn.execute("DELETE FROM sessions WHERE token=?", (tok,))
        conn.commit()
        conn.close()
    except Exception:
        log.exception("session_drop")


def log_event(kind, model, ok, ms, tokens=0, err=""):
    """يسجّل نداءً واحداً (بلا أي محتوى: لا دروس ولا أسماء تلاميذ)، ولا يعطّل التطبيق أبداً إن فشل."""
    try:
        import hashlib
        _u = st.session_state.get("user") or {}
        owner = hashlib.md5((_u.get("email") or "guest").encode()).hexdigest()[:8]
        conn = db()
        conn.execute("INSERT INTO events VALUES (?,?,?,?,?,?,?,?)",
                     (datetime.now().isoformat(timespec="seconds"), owner, kind, model, int(ok), int(ms), int(tokens or 0), str(err)[:200]))
        conn.commit()
        conn.close()
    except Exception:
        log.exception("log_event")


def events_summary():
    conn = db()
    rows = conn.execute("SELECT owner, kind, ok, tokens, ts, err FROM events").fetchall()
    conn.close()
    return rows


def admin_stats():
    conn = db()
    accs = conn.execute("SELECT email, used, created FROM accounts ORDER BY created DESC").fetchall()
    n_chats = conn.execute("SELECT COUNT(*) FROM chats").fetchone()[0]
    conn.close()
    return accs, n_chats


def friendly_error(e):
    msg = str(e)
    if "الخدمة غير متاحة" in msg:
        return msg
    low = msg.lower()
    if "rate" in low or "429" in low or "quota" in low:
        return "الخدمة مشغولة حالياً. انتظر دقيقة ثم أعد المحاولة."
    if "timeout" in low or "connection" in low or "network" in low:
        return "انقطع الاتصال لحظة. مكتبك محفوظ. أعد المحاولة بعد قليل."
    return "تعذّر إكمال هذه الخطوة الآن. مكتبك محفوظ. أعد المحاولة بعد قليل."


def desk_control_flow(exc):
    name = type(exc).__name__
    return name in {"RerunException", "StopException", "RerunData", "KeyboardInterrupt", "SystemExit"} or name.endswith("RerunException")


def show_desk_pause():
    st.markdown(
        """<div class="paper-card">
        <div class="paper-kicker">مكتبك محفوظ</div>
        <h3>تعذّر إكمال هذه الخطوة الآن.</h3>
        <p>أعد المحاولة بعد قليل. إن انقطع الإنترنت، أعد فتح الصفحة. ما حفظته يبقى كما هو.</p>
        </div>""",
        unsafe_allow_html=True,
    )
    if st.button("أعد المحاولة", type="primary", use_container_width=True, key="desk_retry"):
        st.rerun()


if not st.session_state.get("_db_ready"):
    init_db()
    st.session_state["_db_ready"] = True
try:
    _schema = db()
    _schema.execute("ALTER TABLE sessions ADD COLUMN desk TEXT")
    _schema.commit()
    _schema.close()
except Exception:
    pass
try:
    _pay_schema = db()
    _pay_schema.execute("""CREATE TABLE IF NOT EXISTS payments (id TEXT PRIMARY KEY, email TEXT, plan TEXT, amount INTEGER, method TEXT, status TEXT, provider_id TEXT, created TEXT, confirmed TEXT)""")
    for _col, _decl in (("plan", "TEXT"), ("paid_until", "TEXT")):
        try:
            _pay_schema.execute(f"ALTER TABLE accounts ADD COLUMN {_col} {_decl}")
        except Exception:
            pass
    _pay_schema.commit()
    _pay_schema.close()
except Exception:
    log.exception("pay schema")
try:
    _voice_schema = db()
    _voice_schema.execute("""CREATE TABLE IF NOT EXISTS voices (id TEXT PRIMARY KEY, email TEXT, kind TEXT, note TEXT, named INTEGER, display_name TEXT, created TEXT, reply TEXT, replied TEXT, seen INTEGER DEFAULT 0)""")
    _voice_schema.commit()
    _voice_schema.close()
except Exception:
    log.exception("voice schema")

# =====================================================================
# المفتاح وعميل OpenAI
# =====================================================================
def configured_key():
    try:
        if "OPENAI_API_KEY" in st.secrets:
            return st.secrets["OPENAI_API_KEY"]
    except Exception:
        pass
    return os.environ.get("OPENAI_API_KEY", "")


def get_client():
    key = configured_key()
    if not key:
        log.error("OPENAI_API_KEY غير مضبوط في إعدادات الخادم")
        raise RuntimeError("الخدمة غير متاحة مؤقتاً. يرجى المحاولة لاحقاً أو التواصل مع المشرف.")
    return OpenAI(api_key=key)


def _setting(name, default):
    try:
        if name in st.secrets:
            return str(st.secrets[name])
    except Exception:
        pass
    return os.environ.get(name, default)


def model_for(kind):
    if kind == "vision":
        return _setting("OPENAI_VISION_MODEL", DEFAULT_VISION_MODEL)
    return _setting("OPENAI_MODEL", DEFAULT_MODEL)


def _is_legacy(model):
    return model.startswith(("gpt-4", "gpt-3"))


def _params(model, temperature, effort, max_out):
    """نماذج الاستدلال الحديثة لا تقبل temperature وتقبل reasoning_effort؛ والقديمة العكس."""
    kw = {}
    if _is_legacy(model):
        if temperature is not None:
            kw["temperature"] = temperature
        if max_out:
            kw["max_completion_tokens"] = max_out
    elif effort:
        kw["reasoning_effort"] = effort
    return kw


def _model_unavailable(e):
    msg = str(e).lower()
    return "model" in msg and any(k in msg for k in ("does not exist", "not found", "access", "not supported", "unsupported", "invalid", "unknown"))


def llm(kind, messages, temperature=None, effort="medium", max_out=None, response_format=None):
    """نداء موحّد لـ OpenAI مع رجوع تلقائي إلى gpt-4o إن لم يتوفر النموذج الجديد."""
    client = get_client()
    models = [model_for(kind)]
    if models[0] != FALLBACK_MODEL:
        models.append(FALLBACK_MODEL)
    for m in models:
        kw = _params(m, temperature, effort, max_out)
        import time as _t
        _t0 = _t.time()
        try:
            if response_format is not None:
                _r = client.beta.chat.completions.parse(model=m, messages=messages, response_format=response_format, **kw)
            else:
                _r = client.chat.completions.create(model=m, messages=messages, **kw)
            log_event(kind, m, True, (_t.time() - _t0) * 1000, getattr(getattr(_r, "usage", None), "total_tokens", 0))
            return _r
        except Exception as e:
            log_event(kind, m, False, (_t.time() - _t0) * 1000, 0, e)
            if m != models[-1] and _model_unavailable(e):
                log.warning("النموذج %s غير متاح (%s). نجرّب %s", m, e, models[-1])
                continue
            raise


def parse_structured(messages, model_cls, temperature=0.3, kind="text", effort="medium"):
    resp = llm(kind, messages, temperature, effort, response_format=model_cls)
    msg = resp.choices[0].message
    if msg.parsed is None:
        raise RuntimeError(msg.refusal or "تعذر على النموذج إنتاج نتيجة منظمة. أعد المحاولة.")
    return msg.parsed


# =====================================================================
# الصور
# =====================================================================
def shrink(b, max_side=1800):
    try:
        from PIL import Image, ImageOps

        im = ImageOps.exif_transpose(Image.open(io.BytesIO(b))).convert("RGB")
        im.thumbnail((max_side, max_side))
        out = io.BytesIO()
        im.save(out, "JPEG", quality=85)
        return out.getvalue()
    except Exception:
        return b


def ready_jpeg(b, max_side=1600):
    """أبقِ JPEG الجاهز إن كان صغيراً ومستقيماً. أعد الضغط فقط عند الحاجة."""
    try:
        from PIL import Image, ImageOps

        im = Image.open(io.BytesIO(b))
        fmt = (im.format or "").upper()
        transposed = ImageOps.exif_transpose(im)
        if (
            fmt in ("JPEG", "JPG")
            and transposed is im
            and im.mode == "RGB"
            and max(im.size) <= max_side
        ):
            return b
        im = transposed.convert("RGB")
        im.thumbnail((max_side, max_side))
        out = io.BytesIO()
        im.save(out, "JPEG", quality=82)
        return out.getvalue()
    except Exception:
        return shrink(coerce_image(b) or b, max_side=max_side)


def data_url(b):
    mime = "image/png" if b[:4] == b"\x89PNG" else "image/jpeg"
    return f"data:{mime};base64,{base64.b64encode(b).decode()}"


def looks_like_refusal(text):
    t = (text or "").strip()
    return len(t) < 120 and bool(re.search(r"(لا أستطيع|آسف|عذراً|sorry|can't|cannot|unable)", t, re.I))


def doc_to_text(name, data, limit=15000):
    """يستخرج نص ملف Word/Excel/CSV/TXT/PDF. يُرجع "" إن لم يجد نصاً."""
    ext = name.lower().rsplit(".", 1)[-1]
    out = ""
    try:
        if ext == "docx":
            d = Document(io.BytesIO(data))
            parts = [p.text for p in d.paragraphs if p.text.strip()]
            for t in d.tables:
                for row in t.rows:
                    parts.append(" | ".join(c.text.strip() for c in row.cells))
            out = "\n".join(parts)
        elif ext in ("xlsx", "xls"):
            sheets = pd.read_excel(io.BytesIO(data), sheet_name=None, header=None)
            out = "\n\n".join(f"[ورقة: {n}]\n" + df.fillna("").astype(str).apply(" | ".join, axis=1).str.cat(sep="\n")
                               for n, df in sheets.items())
        elif ext == "csv":
            out = pd.read_csv(io.BytesIO(data), header=None).fillna("").astype(str).apply(" | ".join, axis=1).str.cat(sep="\n")
        elif ext == "txt":
            out = data.decode("utf-8", errors="ignore")
        elif ext == "pdf":
            from pypdf import PdfReader
            out = "\n".join((pg.extract_text() or "") for pg in PdfReader(io.BytesIO(data)).pages)
        elif ext == "pptx":
            from pptx import Presentation
            parts = []
            for sl in Presentation(io.BytesIO(data)).slides:
                for sh in sl.shapes:
                    if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
                        parts.append(sh.text_frame.text)
            out = "\n".join(parts)
    except Exception:
        log.exception("doc_to_text %s", name)
        return ""
    return out.strip()[:limit]


class UpFile:
    """ملف مرفوع بعد تصحيح اسمه/امتداده حسب محتواه الحقيقي (واتساب وDrive كثيراً ما يحذفان الامتداد)."""

    def __init__(self, name, data):
        self.name, self._b, self.size = name, data, len(data)

    def getvalue(self):
        return self._b


def sniff_ext(data, fallback=""):
    h = data[:8]
    if h.startswith(b"%PDF"):
        return "pdf"
    if h.startswith(b"\x89PNG"):
        return "png"
    if h.startswith(b"\xff\xd8"):
        return "jpg"
    if h.startswith(b"PK"):
        try:
            import zipfile
            names = zipfile.ZipFile(io.BytesIO(data)).namelist()
            if any(n.startswith("word/") for n in names):
                return "docx"
            if any(n.startswith("xl/") for n in names):
                return "xlsx"
            if any(n.startswith("ppt/") for n in names):
                return "pptx"
        except Exception:
            pass
    if h.startswith(b"\xd0\xcf\x11\xe0"):
        return "xls"
    if len(data) >= 12 and data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return "webp"
    if h.startswith(b"GIF8"):
        return "gif"
    if h.startswith(b"BM"):
        return "bmp"
    return fallback


def coerce_image(data):
    """يحوّل أي صورة يفتحها الجهاز (حتى بلا امتداد، أو webp) إلى JPEG."""
    try:
        from PIL import Image, ImageOps

        im = ImageOps.exif_transpose(Image.open(io.BytesIO(data)))
        if im.mode != "RGB":
            im = im.convert("RGB")
        out = io.BytesIO()
        im.save(out, "JPEG", quality=90)
        return out.getvalue()
    except Exception:
        return None


def norm_files(x, allowed):
    """يقبل أي ملف من الجهاز ثم يتحقق منه بمحتواه؛ يُرجع نفس الشكل (قائمة أو ملف واحد أو None)."""
    single = not isinstance(x, (list, tuple))
    items = [] if x is None else ([x] if single else list(x))
    out = []
    for f in items:
        try:
            data = f.getvalue()
        except Exception:
            continue
        if not data:
            continue
        base = f.name.rsplit(".", 1)[0] if "." in f.name else f.name
        old = f.name.rsplit(".", 1)[-1].lower() if "." in f.name else ""
        ext = sniff_ext(data, old if old in allowed else "")
        if ext == "jpg" and "jpeg" in allowed and "jpg" not in allowed:
            ext = "jpeg"
        if ext in ("webp", "gif", "bmp", "jpeg") or ext not in allowed:
            img = coerce_image(data)
            if img and any(t in allowed for t in ("jpg", "jpeg", "png")):
                out.append(UpFile(f"{base}.jpg", img))
                continue
        if ext not in allowed:
            st.warning(f"الملف «{f.name}» من نوع غير مدعوم. المدعوم: " + "، ".join(allowed))
            continue
        out.append(UpFile(f"{base}.{ext}" if ext else base, data))
    if single:
        return out[0] if out else None
    return out


def _digest(data):
    return hashlib.sha1(data).hexdigest()[:12]


def sources_box(key, *, multiple=True, allowed=None, camera=True,
                camera_label="📸 افتح الكاميرا وصوّر الآن",
                file_label="📁 أو اختر من الصور والملفات"):
    """كاميرا تفتح مباشرة، ثم أي صورة أو ملف من الجهاز. الصور تُجمع حتى لو التقطت واحدة بعد أخرى."""
    allowed = allowed or (IMG_TYPES + DOC_TYPES)
    bag = st.session_state.setdefault(f"_shots_{key}", [])
    dismissed = st.session_state.setdefault(f"_shot_dismiss_{key}", set())
    if camera:
        cam = st.camera_input(camera_label, key=f"{key}_cam")
        if cam is not None:
            raw = cam.getvalue()
            sid = _digest(raw)
            if raw and sid not in dismissed and sid not in {x[0] for x in bag}:
                bag.append((sid, f"صورة_{len(bag) + 1}.jpg", coerce_image(raw) or raw))
    up = st.file_uploader(file_label, accept_multiple_files=multiple, key=f"{key}_up")
    uploaded = norm_files(list(up) if up else [], allowed)
    if bag:
        st.caption(f"صور الكاميرا الجاهزة: {len(bag)}. لالتقاط صفحة أخرى اضغط ✕ على الكاميرا ثم صوّر من جديد.")
        cols = st.columns(min(len(bag), 4))
        for i, (sid, name, data) in enumerate(list(bag)):
            col = cols[i % len(cols)]
            col.image(data, caption=name, use_container_width=True)
            if col.button("حذف", key=f"{key}_del_{sid}"):
                dismissed.add(sid)
                st.session_state[f"_shots_{key}"] = [x for x in bag if x[0] != sid]
                st.rerun()
    return [UpFile(name, data) for _, name, data in bag] + list(uploaded or [])


def _hide_cam_inboxes():
    st.html(
        """<script>
        (function () {
          function inboxWrap(box) {
            return box.closest('[data-testid="stElementContainer"]')
              || box.closest('[data-testid="stVerticalBlock"] > div')
              || box.parentElement
              || box;
          }
          function hideInboxes() {
            document.querySelectorAll('[data-testid="stFileUploader"]').forEach(function (box) {
              const wrap = inboxWrap(box);
              const text = ((wrap && wrap.textContent) || "") + " " + (box.textContent || "");
              if (text.indexOf("cam-inbox-") === -1 && text.indexOf("gallery-inbox-") === -1) return;
              wrap.style.setProperty("display", "none", "important");
              wrap.style.setProperty("height", "0", "important");
              wrap.style.setProperty("overflow", "hidden", "important");
              wrap.setAttribute("aria-hidden", "true");
            });
          }
          hideInboxes();
          if (!window.__camInboxWatch) {
            window.__camInboxWatch = new MutationObserver(hideInboxes);
            window.__camInboxWatch.observe(document.body, { childList: true, subtree: true });
          }
        })();
        </script>""",
        unsafe_allow_javascript=True,
    )


def paper_cam_stage(key):
    """كاميرا كبيرة وواضحة. تُرجع صورة JPEG بعد اعتماد الصفحة، أو None."""
    inbox_label = f"cam-inbox-{key}"
    seq = int(st.session_state.get(f"_cam_seq_{key}", 0))
    incoming = st.file_uploader(
        inbox_label, type=["jpg", "jpeg", "png"], key=f"{key}_inbox_{seq}",
    )
    _hide_cam_inboxes()
    dom_key = f"{key}_{seq}"
    st.html(
        f"""<div class="paper-cam" id="paper-cam-{dom_key}">
          <div class="paper-cam-stage">
            <video id="paper-cam-video-{dom_key}" autoplay playsinline muted></video>
            <img id="paper-cam-preview-{dom_key}" alt="" hidden>
            <div class="paper-cam-frame" id="paper-cam-frame-{dom_key}"></div>
            <div class="paper-cam-hint" id="paper-cam-hint-{dom_key}">ضع الورقة داخل الإطار</div>
          </div>
          <div class="paper-cam-bar" id="paper-cam-livebar-{dom_key}" style="display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px;padding:14px 6px 6px;">
            <button type="button" class="paper-cam-side" id="paper-cam-native-{dom_key}" hidden style="background:#334155;color:#fff;border:0;border-radius:12px;padding:12px 6px;font-weight:800;width:100%;min-width:0;">كاميرا النظام</button>
            <button type="button" class="paper-cam-side" id="paper-cam-flip-{dom_key}" style="background:#334155;color:#fff;border:0;border-radius:12px;padding:12px 6px;font-weight:800;width:100%;min-width:0;">الأمامية</button>
            <button type="button" class="paper-cam-side" id="paper-cam-close-{dom_key}" style="background:#334155;color:#fff;border:0;border-radius:12px;padding:12px 6px;font-weight:800;width:100%;min-width:0;">أغلق</button>
            <div class="paper-cam-shot-row" style="grid-column:1/-1;display:flex;justify-content:center;align-items:center;padding-top:4px;">
              <button type="button" class="paper-cam-shutter" id="paper-cam-shot-{dom_key}" aria-label="التقط الصفحة" style="width:78px;height:78px;min-width:78px;border-radius:50%;border:5px solid #fff;background:#8E1B2C;color:#fff;"></button>
            </div>
          </div>
          <div class="paper-cam-preview-actions" id="paper-cam-review-{dom_key}" hidden>
            <button type="button" class="paper-cam-retake" id="paper-cam-retake-{dom_key}" style="background:#fff;color:#1a2744;border:0;border-radius:12px;padding:14px 10px;font-weight:800;">أعد التصوير</button>
            <button type="button" class="paper-cam-keep" id="paper-cam-keep-{dom_key}" style="background:#8E1B2C;color:#fff;border:0;border-radius:12px;padding:14px 10px;font-weight:800;">اعتمد الصفحة</button>
          </div>
          <p class="paper-cam-status" id="paper-cam-status-{dom_key}">الكاميرا تفتح الآن…</p>
          <input id="paper-cam-native-input-{dom_key}" type="file" accept="image/*" capture="environment" hidden>
        </div>
        <script>
        (function () {{
          const key = {json.dumps(dom_key)};
          const inboxLabel = {json.dumps(inbox_label)};
          const video = document.getElementById("paper-cam-video-" + key);
          const preview = document.getElementById("paper-cam-preview-" + key);
          const frame = document.getElementById("paper-cam-frame-" + key);
          const hint = document.getElementById("paper-cam-hint-" + key);
          const livebar = document.getElementById("paper-cam-livebar-" + key);
          const review = document.getElementById("paper-cam-review-" + key);
          const status = document.getElementById("paper-cam-status-" + key);
          const shotBtn = document.getElementById("paper-cam-shot-" + key);
          const nativeBtn = document.getElementById("paper-cam-native-" + key);
          const nativeInput = document.getElementById("paper-cam-native-input-" + key);
          const flipBtn = document.getElementById("paper-cam-flip-" + key);
          const closeBtn = document.getElementById("paper-cam-close-" + key);
          const retakeBtn = document.getElementById("paper-cam-retake-" + key);
          const keepBtn = document.getElementById("paper-cam-keep-" + key);
          if (!video) return;
          if (window.__paperCamStop) window.__paperCamStop();
          let stream = null;
          let blob = null;
          let facing = "environment";
          function setStatus(text) {{ if (status) status.textContent = text; }}
          function stopStream() {{
            if (stream) stream.getTracks().forEach(function (t) {{ t.stop(); }});
            stream = null;
          }}
          function showLive() {{
            preview.hidden = true;
            video.hidden = false;
            frame.hidden = false;
            hint.hidden = false;
            livebar.hidden = false;
            review.hidden = true;
          }}
          function showPreview(url) {{
            preview.src = url;
            preview.hidden = false;
            video.hidden = true;
            frame.hidden = true;
            hint.hidden = true;
            livebar.hidden = true;
            review.hidden = false;
            setStatus("راجع الصفحة: إن كانت واضحة اعتمدها، وإلا أعد التصوير.");
          }}
          function findInbox() {{
            const boxes = Array.from(document.querySelectorAll('[data-testid="stFileUploader"]'));
            const box = boxes.find(function (n) {{
              const wrap = n.closest('[data-testid="stElementContainer"]') || n.parentElement || n;
              const text = ((wrap && wrap.textContent) || "") + " " + (n.textContent || "");
              return text.indexOf(inboxLabel) !== -1;
            }});
            return box ? box.querySelector('input[type="file"]') : null;
          }}
          function pushBlob(fileBlob) {{
            const input = findInbox();
            if (!input) {{
              setStatus("تعذر إرسال الصورة. أعد المحاولة.");
              return;
            }}
            const file = new File([fileBlob], "page.jpg", {{ type: "image/jpeg" }});
            const dt = new DataTransfer();
            dt.items.add(file);
            input.files = dt.files;
            input.dispatchEvent(new Event("change", {{ bubbles: true }}));
            setStatus("جاري حفظ الصفحة…");
          }}
          function layoutBar() {{
            if (!livebar) return;
            const three = nativeBtn && !nativeBtn.hidden;
            livebar.style.setProperty("grid-template-columns", three ? "repeat(3, minmax(0, 1fr))" : "repeat(2, minmax(0, 1fr))", "important");
          }}
          function showNativeFallback(text) {{
            if (nativeBtn) nativeBtn.hidden = false;
            layoutBar();
            setStatus(text);
          }}
          async function waitForFrame() {{
            await new Promise(function (resolve) {{
              if (video.videoWidth) return resolve();
              const done = function () {{ resolve(); }};
              video.addEventListener("loadedmetadata", done, {{ once: true }});
              setTimeout(done, 1200);
            }});
            return video.videoWidth > 0;
          }}
          async function startCam() {{
            stopStream();
            showLive();
            let box = video.getBoundingClientRect();
            for (let wait = 0; wait < 8 && (box.width < 8 || box.height < 8); wait++) {{
              await new Promise(function (resolve) {{ setTimeout(resolve, 150); }});
              box = video.getBoundingClientRect();
            }}
            if (box.width < 8 || box.height < 8) {{
              setStatus("الكاميرا تنتظر الظهور…");
              return;
            }}
            video.muted = true;
            video.playsInline = true;
            video.setAttribute("playsinline", "");
            video.setAttribute("webkit-playsinline", "");
            if (nativeInput) nativeInput.setAttribute("capture", facing);
            if (flipBtn) flipBtn.textContent = facing === "environment" ? "الأمامية" : "الخلفية";
            if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {{
              showNativeFallback("الكاميرا داخل الصفحة غير متاحة. استعمل كاميرا النظام.");
              return;
            }}
            const mild = facing === "user"
              ? {{ facingMode: {{ ideal: "user" }}, width: {{ ideal: 1280 }}, height: {{ ideal: 720 }} }}
              : {{ facingMode: {{ ideal: "environment" }}, width: {{ ideal: 1280 }}, height: {{ ideal: 720 }} }};
            const plain = facing === "user" ? {{ facingMode: "user" }} : {{ facingMode: "environment" }};
            const tries = [mild, plain, true];
            let opened = false;
            for (let i = 0; i < tries.length; i++) {{
              try {{
                stream = await navigator.mediaDevices.getUserMedia({{ audio: false, video: tries[i] }});
                video.srcObject = stream;
                await video.play();
                if (!(await waitForFrame())) {{
                  stopStream();
                  video.srcObject = null;
                  continue;
                }}
                opened = true;
                if (nativeBtn) nativeBtn.hidden = true;
                layoutBar();
                const mode = (stream.getVideoTracks()[0].getSettings() || {{}}).facingMode;
                if (facing === "environment" && mode === "user" && i < tries.length - 1) {{
                  stopStream();
                  video.srcObject = null;
                  opened = false;
                  continue;
                }}
                setStatus(mode === "user"
                  ? "الكاميرا الأمامية جاهزة. صوّر الصفحة ثم اعتمدها."
                  : "الكاميرا الخلفية جاهزة. صوّر الصفحة ثم اعتمدها.");
                break;
              }} catch (err) {{
                stopStream();
                video.srcObject = null;
              }}
            }}
            if (!opened) {{
              showNativeFallback("الصورة لم تظهر. اسمح بالكاميرا، أو استعمل كاميرا النظام.");
            }}
          }}
          function capture() {{
            if (!video.videoWidth) {{
              setStatus("انتظر حتى تظهر الصورة بوضوح ثم التقط.");
              return;
            }}
            const canvas = document.createElement("canvas");
            canvas.width = video.videoWidth;
            canvas.height = video.videoHeight;
            canvas.getContext("2d").drawImage(video, 0, 0);
            const maxSide = 1800;
            const scale = Math.min(1, maxSide / Math.max(canvas.width, canvas.height));
            if (scale < 1) {{
              const slim = document.createElement("canvas");
              slim.width = Math.round(canvas.width * scale);
              slim.height = Math.round(canvas.height * scale);
              slim.getContext("2d").drawImage(canvas, 0, 0, slim.width, slim.height);
              canvas.width = slim.width;
              canvas.height = slim.height;
              canvas.getContext("2d").drawImage(slim, 0, 0);
            }}
            canvas.toBlob(function (out) {{
              if (!out) {{ setStatus("تعذر التقاط الصفحة."); return; }}
              blob = out;
              showPreview(URL.createObjectURL(out));
            }}, "image/jpeg", 0.86);
          }}
          if (livebar) {{
            livebar.style.setProperty("display", "grid", "important");
            livebar.style.setProperty("grid-template-columns", nativeBtn && !nativeBtn.hidden ? "repeat(3, minmax(0, 1fr))" : "repeat(2, minmax(0, 1fr))", "important");
            livebar.style.setProperty("gap", "8px", "important");
          }}
          [nativeBtn, flipBtn, closeBtn].forEach(function (btn) {{
            if (!btn) return;
            btn.style.setProperty("width", "100%", "important");
            btn.style.setProperty("min-width", "0", "important");
          }});
          if (shotBtn) {{
            shotBtn.style.setProperty("width", "78px", "important");
            shotBtn.style.setProperty("height", "78px", "important");
            shotBtn.style.setProperty("max-width", "78px", "important");
            shotBtn.style.setProperty("border-radius", "50%", "important");
            shotBtn.style.setProperty("padding", "0", "important");
          }}
          shotBtn && shotBtn.addEventListener("click", capture);
          retakeBtn && retakeBtn.addEventListener("click", function () {{
            blob = null;
            startCam();
          }});
          keepBtn && keepBtn.addEventListener("click", function () {{
            if (blob) pushBlob(blob);
          }});
          nativeBtn && nativeBtn.addEventListener("click", function () {{ nativeInput && nativeInput.click(); }});
          flipBtn && flipBtn.addEventListener("click", function () {{
            facing = facing === "environment" ? "user" : "environment";
            startCam();
          }});
          nativeInput && nativeInput.addEventListener("change", function () {{
            const file = nativeInput.files && nativeInput.files[0];
            if (!file) return;
            blob = file;
            showPreview(URL.createObjectURL(file));
          }});
          closeBtn && closeBtn.addEventListener("click", function () {{
            stopStream();
            const buttons = Array.from(document.querySelectorAll("button"));
            const close = buttons.find(function (b) {{ return (b.innerText || "").trim() === "أغلق الكاميرا"; }});
            if (close) close.click();
          }});
          window.__paperCamStop = stopStream;
          window.addEventListener("pagehide", stopStream);
          startCam();
        }})();
        </script>""",
        unsafe_allow_javascript=True,
    )
    if incoming is None:
        return None
    raw = incoming.getvalue()
    jpg = coerce_image(raw) or raw
    st.session_state[f"_cam_seq_{key}"] = seq + 1
    return jpg


def phone_shot(key):
    """كاميرا داخل الصفحة. تُجرَّب أولاً عند كل ضغطة. إن رفضها الهاتف فعلاً، تفتح الضغطة التالية كاميرا الهاتف. تُرجع صورة JPEG أو None."""
    inbox_label = f"cam-inbox-{key}"
    seq = int(st.session_state.get(f"_cam_seq_{key}", 0))
    incoming = st.file_uploader(
        inbox_label, type=["jpg", "jpeg", "png", "webp", "heic", "heif"], key=f"{key}_inbox_{seq}",
    )
    _hide_cam_inboxes()
    dom_key = f"{key}_{seq}"
    st.html(
        f"""<div class="phone-shot" id="phone-shot-{dom_key}">
          <label class="phone-shot-main" id="phone-shot-rear-{dom_key}">صوّر الصفحة</label>
          <p class="phone-shot-status" id="phone-shot-note-{dom_key}" hidden></p>
        </div>
        <div class="paper-cam" id="paper-cam-{dom_key}" hidden>
          <div class="paper-cam-stage">
            <video id="paper-cam-video-{dom_key}" autoplay playsinline muted webkit-playsinline></video>
            <div class="paper-cam-frame"></div>
            <div class="paper-cam-hint">ضع الورقة داخل الإطار</div>
          </div>
          <div class="paper-cam-bar paper-cam-bar-live">
            <button type="button" class="paper-cam-side" id="paper-cam-close-{dom_key}">أغلق</button>
            <div class="paper-cam-shot-row">
              <button type="button" class="paper-cam-shutter" id="paper-cam-shot-{dom_key}" aria-label="التقط الصفحة"></button>
            </div>
          </div>
          <button type="button" class="paper-cam-retry" id="paper-cam-allow-{dom_key}" hidden>اسمح بالكاميرا</button>
          <p class="paper-cam-status" id="paper-cam-status-{dom_key}">الكاميرا تفتح الآن…</p>
        </div>
        <script>
        (function () {{
          const key = {json.dumps(dom_key)};
          const inboxLabel = {json.dumps(inbox_label)};
          const openBox = document.getElementById("phone-shot-" + key);
          const camBox = document.getElementById("paper-cam-" + key);
          const rearBtn = document.getElementById("phone-shot-rear-" + key);
          const note = document.getElementById("phone-shot-note-" + key);
          const closeBtn = document.getElementById("paper-cam-close-" + key);
          const shotBtn = document.getElementById("paper-cam-shot-" + key);
          const allowBtn = document.getElementById("paper-cam-allow-" + key);
          const video = document.getElementById("paper-cam-video-" + key);
          const status = document.getElementById("paper-cam-status-" + key);
          if (!rearBtn || !video) return;
          if (video.srcObject) {{
            video.srcObject.getTracks().forEach(function (t) {{ t.stop(); }});
            video.srcObject = null;
          }}
          let stream = null;
          let busy = false;
          function setStatus(text) {{ if (status) status.textContent = text; }}
          function stopStream() {{
            if (stream) stream.getTracks().forEach(function (t) {{ t.stop(); }});
            stream = null;
            if (video) video.srcObject = null;
          }}
          function inboxBox() {{
            const boxes = Array.from(document.querySelectorAll('[data-testid="stFileUploader"]'));
            return boxes.find(function (n) {{
              const wrap = n.closest('[data-testid="stElementContainer"]') || n.parentElement || n;
              const text = ((wrap && wrap.textContent) || "") + " " + (n.textContent || "");
              return text.indexOf(inboxLabel) !== -1;
            }}) || null;
          }}
          function findInbox() {{
            const box = inboxBox();
            const inBox = box ? box.querySelector('input[type="file"]') : null;
            if (inBox) return inBox;
            return rearBtn ? rearBtn.querySelector('input[type="file"]') : null;
          }}
          function restoreInPage() {{
            const input = rearBtn ? rearBtn.querySelector('input[type="file"]') : null;
            const box = inboxBox();
            if (input && box) {{
              box.appendChild(input);
              input.removeAttribute("capture");
              input.style.position = "";
              input.style.inset = "";
              input.style.width = "";
              input.style.height = "";
              input.style.opacity = "";
              input.style.display = "";
              input.style.zIndex = "";
              input.style.cursor = "";
            }}
            if (note) {{
              note.hidden = true;
              note.textContent = "";
            }}
          }}
          function phoneDevice() {{
            const ua = navigator.userAgent || "";
            if (/Android|iPhone|iPad|iPod/i.test(ua)) return true;
            return (navigator.maxTouchPoints || 0) > 1 && Math.min(screen.width || 0, screen.height || 0) <= 900;
          }}
          function shrinkShot(file) {{
            const image = (file.type || "").indexOf("image/") === 0 || /\\.(jpe?g|png|webp|heic|heif)$/i.test(file.name || "");
            if (!image) return Promise.resolve(file);
            return new Promise(function (resolve) {{
              const img = new Image();
              const url = URL.createObjectURL(file);
              img.onload = function () {{
                const maxSide = 1600;
                const scale = Math.min(1, maxSide / Math.max(img.width, img.height));
                const canvas = document.createElement("canvas");
                canvas.width = Math.max(1, Math.round(img.width * scale));
                canvas.height = Math.max(1, Math.round(img.height * scale));
                canvas.getContext("2d").drawImage(img, 0, 0, canvas.width, canvas.height);
                canvas.toBlob(function (blob) {{
                  URL.revokeObjectURL(url);
                  resolve(blob ? new File([blob], "page.jpg", {{ type: "image/jpeg" }}) : file);
                }}, "image/jpeg", 0.82);
              }};
              img.onerror = function () {{ URL.revokeObjectURL(url); resolve(file); }};
              img.src = url;
            }});
          }}
          function bindNativeShot(input) {{
            if (!input || input.dataset.nativeBound === "1") return;
            input.dataset.nativeBound = "1";
            input.addEventListener("change", function (ev) {{
              if (input.dataset.shrinkPass === "1") {{ input.dataset.shrinkPass = ""; return; }}
              const file = input.files && input.files[0];
              if (!file) return;
              ev.stopImmediatePropagation();
              shrinkShot(file).then(function (ready) {{
                const dt = new DataTransfer();
                dt.items.add(ready);
                input.dataset.shrinkPass = "1";
                input.files = dt.files;
                input.dispatchEvent(new Event("change", {{ bubbles: true }}));
              }}).catch(function () {{
                input.dataset.shrinkPass = "1";
                input.dispatchEvent(new Event("change", {{ bubbles: true }}));
              }});
            }}, true);
          }}
          function usePhoneCamera() {{
            stopStream();
            showAllow(false);
            if (camBox) camBox.hidden = true;
            if (openBox) openBox.hidden = false;
            if (rearBtn) rearBtn.style.position = "relative";
            if (note) {{
              note.hidden = false;
              note.textContent = "اضغط «صوّر الصفحة» لفتح كاميرا الهاتف.";
            }}
            let tries = 0;
            (function bootNative() {{
              if (placeNativeShot()) return;
              tries += 1;
              if (tries < 30) setTimeout(bootNative, 120);
            }})();
          }}
          function placeNativeShot() {{
            const input = findInbox();
            if (!input || !rearBtn) return false;
            rearBtn.appendChild(input);
            input.setAttribute("accept", "image/*");
            input.setAttribute("capture", "environment");
            input.multiple = false;
            input.style.position = "absolute";
            input.style.inset = "0";
            input.style.width = "100%";
            input.style.height = "100%";
            input.style.opacity = "0";
            input.style.display = "block";
            input.style.zIndex = "5";
            input.style.cursor = "pointer";
            bindNativeShot(input);
            return true;
          }}
          function waitForFrame() {{
            return new Promise(function (resolve) {{
              if (video.videoWidth) return resolve(true);
              let finished = false;
              const check = function () {{
                if (finished || !video.videoWidth) return;
                finished = true;
                resolve(true);
              }};
              video.addEventListener("loadedmetadata", check);
              video.addEventListener("loadeddata", check);
              video.addEventListener("playing", check);
              setTimeout(function () {{
                if (finished) return;
                finished = true;
                resolve(video.videoWidth > 0);
              }}, 4000);
            }});
          }}
          function rearLabel(label) {{
            return /back|rear|environment|خلف|arrière|trasera|world/i.test(label || "");
          }}
          function sleep(ms) {{
            return new Promise(function (resolve) {{ setTimeout(resolve, ms); }});
          }}
          function showAllow(on) {{
            if (allowBtn) allowBtn.hidden = !on;
          }}
          function inAppBrowser() {{
            const ua = navigator.userAgent || "";
            return /WhatsApp|FBAN|FBAV|Instagram|Line\\//i.test(ua);
          }}
          function camErrorText(err) {{
            const name = (err && err.name) || "";
            if (name === "NotAllowedError" || name === "PermissionDeniedError") {{
              return "اضغط «صوّر الصفحة» لفتح كاميرا الهاتف.";
            }}
            if (name === "NotReadableError" || name === "AbortError" || name === "TrackStartError") {{
              return "الكاميرا مشغولة الآن. أغلق ثم اضغط «صوّر الصفحة» مرة أخرى.";
            }}
            return "تعذر فتح الكاميرا. أغلق ثم أعد المحاولة.";
          }}
          async function openStream(constraints) {{
            try {{
              return await navigator.mediaDevices.getUserMedia({{ audio: false, video: constraints }});
            }} catch (err) {{
              const name = (err && err.name) || "";
              if (name === "NotReadableError" || name === "AbortError" || name === "TrackStartError") {{
                await sleep(800);
                return await navigator.mediaDevices.getUserMedia({{ audio: false, video: constraints }});
              }}
              throw err;
            }}
          }}
          async function openRearStream() {{
            const tries = [
              {{ facingMode: {{ ideal: "environment" }}, width: {{ ideal: 1920 }}, height: {{ ideal: 1080 }} }},
              {{ facingMode: {{ ideal: "environment" }} }},
              {{ facingMode: "environment" }},
              true
            ];
            let lastErr = null;
            for (let i = 0; i < tries.length; i++) {{
              try {{
                return await openStream(tries[i]);
              }} catch (err) {{
                lastErr = err;
                const name = (err && err.name) || "";
                if (name === "NotAllowedError" || name === "PermissionDeniedError") throw err;
              }}
            }}
            throw lastErr || new Error("camera");
          }}
          async function playPreview() {{
            video.muted = true;
            video.defaultMuted = true;
            video.playsInline = true;
            video.setAttribute("muted", "");
            video.setAttribute("playsinline", "");
            video.setAttribute("webkit-playsinline", "");
            video.setAttribute("autoplay", "");
            video.hidden = false;
            video.style.display = "block";
            video.srcObject = stream;
            try {{ await video.play(); }} catch (err) {{
              try {{ await video.play(); }} catch (err2) {{}}
            }}
            return await waitForFrame();
          }}
          async function preferRear(current) {{
            const track = current.getVideoTracks()[0];
            const settings = (track && track.getSettings && track.getSettings()) || {{}};
            if (settings.facingMode !== "user") return current;
            let rear = null;
            try {{
              const devices = await navigator.mediaDevices.enumerateDevices();
              const cams = devices.filter(function (d) {{ return d.kind === "videoinput"; }});
              rear = cams.find(function (d) {{ return rearLabel(d.label); }});
            }} catch (err) {{
              return current;
            }}
            if (!rear || !rear.deviceId || settings.deviceId === rear.deviceId) return current;
            current.getTracks().forEach(function (t) {{ t.stop(); }});
            if (video.srcObject === current) video.srcObject = null;
            await sleep(800);
            try {{
              return await openStream({{ deviceId: {{ exact: rear.deviceId }} }});
            }} catch (err) {{
              await sleep(800);
              try {{ return await openRearStream(); }} catch (err2) {{
                try {{ return await openStream(true); }} catch (err3) {{ return null; }}
              }}
            }}
          }}
          async function startCam() {{
            const hadStream = !!stream;
            stopStream();
            if (hadStream) await sleep(800);
            if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {{
              if (phoneDevice()) {{
                usePhoneCamera();
                return;
              }}
              setStatus("تعذر فتح الكاميرا. أغلق ثم أعد المحاولة.");
              return;
            }}
            showAllow(false);
            try {{
              stream = await openRearStream();
              if (openBox) openBox.hidden = true;
              if (camBox) camBox.hidden = false;
              if (camBox && camBox.scrollIntoView) camBox.scrollIntoView({{ block: "start", inline: "nearest" }});
              setStatus("الكاميرا تفتح الآن…");
              if (!(await playPreview())) {{
                stopStream();
                await sleep(800);
                stream = await openStream(true);
                if (!(await playPreview())) {{
                  stopStream();
                  setStatus("الصورة لم تظهر. أغلق ثم أعد المحاولة.");
                  return;
                }}
              }}
              if (!phoneDevice()) {{
                const switched = await preferRear(stream);
                if (!switched) {{
                  await sleep(800);
                  stream = await openStream(true);
                  if (!(await playPreview())) {{
                    stopStream();
                    setStatus("الصورة لم تظهر. أغلق ثم أعد المحاولة.");
                    return;
                  }}
                }} else if (switched !== stream) {{
                  stream = switched;
                  if (!(await playPreview())) {{
                    stopStream();
                    await sleep(800);
                    stream = await openStream(true);
                    if (!(await playPreview())) {{
                      stopStream();
                      setStatus("الصورة لم تظهر. أغلق ثم أعد المحاولة.");
                      return;
                    }}
                  }}
                }}
              }}
              showAllow(false);
              setStatus("الكاميرا جاهزة. صوّر الصفحة.");
            }} catch (err) {{
              stopStream();
              const name = (err && err.name) || "";
              if (name === "NotAllowedError" || name === "PermissionDeniedError") {{
                usePhoneCamera();
                return;
              }}
              showAllow(false);
              setStatus(camErrorText(err));
            }}
          }}
          function pushFile(file) {{
            const input = findInbox();
            if (!input) {{
              setStatus("تعذر حفظ الصفحة. حدّث الصفحة ثم أعد التصوير.");
              return;
            }}
            const dt = new DataTransfer();
            dt.items.add(file);
            input.files = dt.files;
            input.dispatchEvent(new Event("change", {{ bubbles: true }}));
            setStatus("جاري حفظ الصفحة…");
          }}
          function canvasShot() {{
            return new Promise(function (resolve) {{
              const canvas = document.createElement("canvas");
              const maxSide = 1600;
              const scale = Math.min(1, maxSide / Math.max(video.videoWidth, video.videoHeight));
              canvas.width = Math.max(1, Math.round(video.videoWidth * scale));
              canvas.height = Math.max(1, Math.round(video.videoHeight * scale));
              canvas.getContext("2d").drawImage(video, 0, 0, canvas.width, canvas.height);
              canvas.toBlob(function (blob) {{ resolve(blob); }}, "image/jpeg", 0.82);
            }});
          }}
          async function stillShot() {{
            const track = stream && stream.getVideoTracks()[0];
            if (track && window.ImageCapture) {{
              try {{
                const photo = await new ImageCapture(track).takePhoto();
                if (photo) return await shrinkShot(new File([photo], "page.jpg", {{ type: photo.type || "image/jpeg" }}));
              }} catch (err) {{}}
            }}
            return await canvasShot();
          }}
          function showSaving() {{
            stopStream();
            if (camBox) camBox.hidden = true;
            if (openBox) openBox.hidden = false;
            if (note) {{
              note.hidden = false;
              note.textContent = "جاري حفظ الصفحة…";
            }}
          }}
          async function capture() {{
            if (busy) return;
            if (!video.videoWidth) {{
              setStatus("انتظر حتى تظهر الصورة بوضوح ثم التقط.");
              return;
            }}
            busy = true;
            setStatus("جاري حفظ الصفحة…");
            const blob = await stillShot();
            if (!blob) {{
              busy = false;
              setStatus("تعذر التقاط الصفحة.");
              return;
            }}
            showSaving();
            pushFile(new File([blob], "page.jpg", {{ type: blob.type || "image/jpeg" }}));
          }}
          function openCam() {{
            restoreInPage();
            startCam();
          }}
          function closeCam() {{
            stopStream();
            busy = false;
            showAllow(false);
            if (camBox) camBox.hidden = true;
            if (openBox) openBox.hidden = false;
          }}
          rearBtn.addEventListener("click", function () {{
            if (rearBtn.querySelector('input[type="file"]')) return;
            openCam();
          }});
          if (phoneDevice() && navigator.permissions && navigator.permissions.query) {{
            navigator.permissions.query({{ name: "camera" }}).then(function (perm) {{
              perm.onchange = function () {{
                if (perm.state === "granted" || perm.state === "prompt") restoreInPage();
              }};
            }}).catch(function () {{}});
          }}
          window.addEventListener("pageshow", function () {{
            restoreInPage();
          }});
          allowBtn && allowBtn.addEventListener("click", startCam);
          closeBtn && closeBtn.addEventListener("click", closeCam);
          shotBtn && shotBtn.addEventListener("click", capture);
          video.addEventListener("click", function () {{ if (video.paused) video.play(); }});
          window.addEventListener("pagehide", stopStream);
        }})();
        </script>""",
        unsafe_allow_javascript=True,
    )
    if incoming is None:
        return None
    raw = incoming.getvalue()
    jpg = ready_jpeg(raw)
    st.session_state[f"_cam_seq_{key}"] = seq + 1
    return jpg


def close_other_cameras(keep=None):
    for name in list(st.session_state.keys()):
        if str(name).startswith("_cam_open_") and name != f"_cam_open_{keep}":
            st.session_state[name] = False
    if keep != "calib_live":
        st.session_state.calib_cam_open = False
    if keep != "grade_live":
        st.session_state.grade_cam_open = False


def gallery_box(inbox_label):
    """زرّان مثل Gemini: صور وملفات، بلا كاميرا."""
    dom = re.sub(r"[^A-Za-z0-9_-]", "_", inbox_label)
    st.html(
        f"""        <div class="gallery-pick" id="gallery-{dom}">
          <label class="gallery-pick-btn" id="gallery-photos-{dom}">
            <b>صور</b>
            <span>Photos</span>
          </label>
          <button type="button" class="gallery-pick-btn" id="gallery-files-{dom}">
            <b>ملفات</b>
            <span>Files</span>
          </button>
        </div>
        <script>
        (function () {{
          const inboxLabel = {json.dumps(inbox_label)};
          const photos = document.getElementById("gallery-photos-" + {json.dumps(dom)});
          const files = document.getElementById("gallery-files-" + {json.dumps(dom)});
          function realInput() {{
            const boxes = Array.from(document.querySelectorAll('[data-testid="stFileUploader"]'));
            const box = boxes.find(function (n) {{
              const wrap = n.closest('[data-testid="stElementContainer"]') || n.parentElement || n;
              const text = ((wrap && wrap.textContent) || "") + " " + (n.textContent || "");
              return text.indexOf(inboxLabel) !== -1;
            }});
            return box ? box.querySelector('input[type="file"]') : null;
          }}
          function place(host, accept) {{
            const input = realInput();
            if (!input || !host) return null;
            host.appendChild(input);
            input.removeAttribute("capture");
            input.setAttribute("accept", accept);
            input.multiple = true;
            input.style.position = "absolute";
            input.style.inset = "0";
            input.style.width = "100%";
            input.style.height = "100%";
            input.style.opacity = "0";
            input.style.display = "block";
            input.style.zIndex = "5";
            input.style.cursor = "pointer";
            bindShrink(input);
            return input;
          }}
          function bindShrink(input) {{
            if (!input || input.dataset.shrinkBound === "1") return;
            input.dataset.shrinkBound = "1";
            input.addEventListener("change", function (ev) {{
              if (input.dataset.shrinkPass === "1") {{ input.dataset.shrinkPass = ""; return; }}
              const files = Array.from(input.files || []);
              if (!files.length) return;
              ev.stopImmediatePropagation();
              Promise.all(files.map(shrinkFile)).then(function (ready) {{
                const dt = new DataTransfer();
                ready.forEach(function (file) {{ dt.items.add(file); }});
                input.dataset.shrinkPass = "1";
                input.files = dt.files;
                input.dispatchEvent(new Event("change", {{ bubbles: true }}));
              }}).catch(function () {{
                input.dataset.shrinkPass = "1";
                input.dispatchEvent(new Event("change", {{ bubbles: true }}));
              }});
            }}, true);
          }}
          function shrinkFile(file) {{
            const image = (file.type || "").indexOf("image/") === 0 || /\\.(jpe?g|png|webp|heic|heif)$/i.test(file.name || "");
            if (!image) return Promise.resolve(file);
            return new Promise(function (resolve) {{
              const img = new Image();
              const url = URL.createObjectURL(file);
              img.onload = function () {{
                const maxSide = 1600;
                const scale = Math.min(1, maxSide / Math.max(img.width, img.height));
                const canvas = document.createElement("canvas");
                canvas.width = Math.max(1, Math.round(img.width * scale));
                canvas.height = Math.max(1, Math.round(img.height * scale));
                canvas.getContext("2d").drawImage(img, 0, 0, canvas.width, canvas.height);
                canvas.toBlob(function (blob) {{
                  URL.revokeObjectURL(url);
                  resolve(blob ? new File([blob], (file.name || "photo").replace(/\\.[^.]+$/, "") + ".jpg", {{ type: "image/jpeg" }}) : file);
                }}, "image/jpeg", 0.82);
              }};
              img.onerror = function () {{ URL.revokeObjectURL(url); resolve(file); }};
              img.src = url;
            }});
          }}
          let tries = 0;
          function boot() {{
            if (place(photos, "image/*")) return;
            tries += 1;
            if (tries < 30) setTimeout(boot, 120);
          }}
          boot();
          if (window.MutationObserver) {{
            const watch = new MutationObserver(function () {{
              const inPhotos = photos && photos.querySelector('input[type="file"]');
              const inFiles = files && files.querySelector('input[type="file"]');
              if (!inPhotos && !inFiles) place(photos, "image/*");
            }});
            watch.observe(document.body, {{ childList: true, subtree: true }});
          }}
          photos && photos.addEventListener("pointerdown", function () {{ place(photos, "image/*"); }});
          files && files.addEventListener("pointerdown", function () {{
            place(files, ".pdf,.doc,.docx,.txt,.png,.jpg,.jpeg,.webp,image/*");
          }});
          files && files.addEventListener("click", function () {{
            const input = place(files, ".pdf,.doc,.docx,.txt,.png,.jpg,.jpeg,.webp,image/*");
            if (input) input.click();
          }});
        }})();
        </script>""",
        unsafe_allow_javascript=True,
    )


def capture_sources(key, *, file_label="المعرض — أي صورة أو ملف من الهاتف", multiple=True, allowed=None, camera_only=False):
    """زر يفتح كاميرا حية كبيرة، ثم خانة المعرض."""
    allowed = allowed or (IMG_TYPES + DOC_TYPES)
    bag = st.session_state.setdefault(f"_shots_{key}", [])
    dismissed = st.session_state.setdefault(f"_shot_dismiss_{key}", set())
    shot = phone_shot(key)
    if shot:
        sid = _digest(shot)
        if sid not in dismissed and sid not in {x[0] for x in bag}:
            bag.append((sid, f"صورة_{len(bag) + 1}.jpg", shot))
        st.rerun()
    uploaded = []
    if not camera_only:
        inbox = f"gallery-inbox-{key}"
        up = st.file_uploader(inbox, accept_multiple_files=multiple, key=f"{key}_up")
        _hide_cam_inboxes()
        gallery_box(inbox)
        uploaded = norm_files(list(up) if isinstance(up, list) else ([up] if up else []), allowed)
        kept_up = []
        for f in uploaded or []:
            data = f.getvalue()
            if is_image_name(f.name) or coerce_image(data):
                data = ready_jpeg(data)
                f = UpFile(f.name.rsplit(".", 1)[0] + ".jpg", data)
            sid = _digest(data)
            if sid in dismissed:
                continue
            kept_up.append((sid, f))
        uploaded = [f for _, f in kept_up]
        if kept_up:
            st.caption(f"من المعرض: {len(kept_up)}")
            for sid, f in kept_up:
                data = f.getvalue()
                if is_image_name(f.name):
                    st.image(data, caption=f.name, use_container_width=True)
                else:
                    st.write(f"ملف: {f.name}")
                if st.button("حذف", key=f"{key}_updel_{sid}"):
                    dismissed.add(sid)
                    st.rerun()
    if bag:
        st.caption(f"الصفحات المصوَّرة: {len(bag)}")
        cols = st.columns(min(len(bag), 3))
        for i, (sid, name, data) in enumerate(list(bag)):
            col = cols[i % len(cols)]
            col.image(data, caption=name, use_container_width=True)
            if col.button("حذف", key=f"{key}_del_{sid}"):
                dismissed.add(sid)
                st.session_state[f"_shots_{key}"] = [x for x in bag if x[0] != sid]
                st.rerun()
    return [UpFile(name, data) for _, name, data in bag] + list(uploaded or [])


def is_image_name(name):
    return name.lower().rsplit(".", 1)[-1] in IMG_TYPES


class PageImg:
    """صفحة صورة مأخوذة من ملف PDF، بنفس واجهة الملف المرفوع."""

    def __init__(self, name, data):
        self.name, self._b = name, data

    def getvalue(self):
        return self._b


def pdf_pages_png(data, max_pages=8):
    """يحوّل صفحات PDF إلى صور PNG (يحتاج مكتبة pymupdf)."""
    try:
        import fitz
        out = []
        with fitz.open(stream=data, filetype="pdf") as d:
            for i, pg in enumerate(d):
                if i >= max_pages:
                    break
                out.append(pg.get_pixmap(dpi=130).tobytes("png"))
        return out
    except Exception:
        log.exception("pdf render")
        return []


def expand_pages(files):
    """يحوّل أي PDF في القائمة إلى صفحات صور، ويُبقي الصور كما هي."""
    out = []
    for f in files:
        if f.name.lower().endswith(".pdf"):
            for k, b in enumerate(pdf_pages_png(f.getvalue()), 1):
                out.append(PageImg(f"{f.name} (ص{k})", b))
        else:
            out.append(f)
    return out


def read_any(name, data):
    """يقرأ نص أي ملف: صورة (OCR) أو Word/Excel/PowerPoint/PDF (وPDF الممسوح ضوئياً عبر OCR)."""
    if is_image_name(name):
        return (ocr_image(shrink(data)) or "").strip()
    t = doc_to_text(name, data)
    if not t and name.lower().endswith(".pdf"):
        parts = [ocr_image(shrink(b)) or "" for b in pdf_pages_png(data, 6)]
        t = "\n".join(x for x in parts if x).strip()
    return t


def ocr_image(b):
    r = llm(
        "vision", temperature=0, effort="low", max_out=3000,
        messages=[
            {"role": "system", "content": "أنت أداة نسخ نصوص (OCR). الصور التي تصلك صفحات تعليمية (دروس، تمارين، امتحانات) يرفعها أستاذ. "
                                          "انسخ كل النص المكتوب بدقة وبلغته الأصلية وبنفس ترتيبه، بما فيه الكتابة اليدوية. "
                                          "صِف الرسوم والجداول والخرائط بإيجاز بين أقواس مربعة. لا تضف أي تعليق أو شرح."},
            {"role": "user", "content": [{"type": "text", "text": "انسخ النص الموجود في هذه الصفحة."},
                                         {"type": "image_url", "image_url": {"url": data_url(b)}}]},
        ],
    )
    return r.choices[0].message.content or ""


def extract_style(images, kind_label, texts=()):
    parts = [{"type": "text", "text": f"هذه صور لـ{kind_label} كتبها أستاذ. حلّل بنيتها وأسلوبها واكتب تعليمات موجزة بصيغة الأمر "
                                      "يستطيع مساعد آخر اتباعها ليكتب وثائق جديدة بنفس الطريقة: ترتيب الأقسام وعناوينها، نوع الأسئلة والأنشطة، "
                                      "توزيع النقاط، الصياغة والمصطلحات واللغة. لا تنقل محتوى الدرس نفسه، فقط الطريقة. في حدود 12 سطراً."}]
    for t in texts:
        parts.append({"type": "text", "text": "نص ملف مرفق:\n" + t})
    for b in images:
        parts.append({"type": "image_url", "image_url": {"url": data_url(shrink(b))}})
    r = llm("vision", [{"role": "user", "content": parts}], temperature=0.2, effort="low", max_out=1200)
    return r.choices[0].message.content or ""


def extract_grading_method(papers):
    parts = [{"type": "text", "text":
              "هذه أوراق فرض صحّحها أستاذ تونسي بيده. على الأوراق علاماته وملاحظاته. "
              "استخرج طريقته في التصحيح فقط. لا تنقل أجوبة التلاميذ ولا أسماءهم. "
              "اكتب تعليمات موجزة بصيغة الأمر يستطيع مصحح آخر اتباعها: "
              "متى يعطي ربع نقطة أو نصف نقطة، ومتى يقبل المعنى ولو اختلفت الصياغة، "
              "وكيف يوزّع النقاط على العناصر، وماذا يخصم، وكيف يكتب الملاحظة على الورقة. "
              "في حدود 14 سطراً."}]
    for i, pages in enumerate(papers, 1):
        parts.append({"type": "text", "text": f"الورقة المصححة رقم {i}:"})
        for b in pages:
            parts.append({"type": "image_url", "image_url": {"url": data_url(shrink(b))}})
    r = llm("vision", [{"role": "user", "content": parts}], temperature=0.2, effort="low", max_out=1400)
    return r.choices[0].message.content or ""


# =====================================================================
# الاشتراك والدفع
# =====================================================================
def app_url():
    return (_setting("APP_URL", LIVE_APP_URL) or LIVE_APP_URL).rstrip("/")


def flouci_public():
    return (_setting("FLOUCI_PUBLIC", "") or _setting("FLOUCI_PUBLIC_KEY", "")).strip()


def flouci_secret():
    return (_setting("FLOUCI_SECRET", "") or _setting("FLOUCI_SECRET_KEY", "")).strip()


def flouci_ready():
    return bool(flouci_public() and flouci_secret())


def pay_holder():
    return _setting("PAY_HOLDER", "").strip()


def pay_rib():
    return _setting("PAY_RIB", "").strip()


def pay_post():
    return _setting("PAY_POST", "").strip()


def transfer_ready():
    return bool(pay_holder() and (pay_rib() or pay_post()))


def _parse_day(value):
    try:
        return datetime.strptime(str(value or "")[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


def account_plan(email):
    if not email:
        return {"paid": False, "until": "", "plan": ""}
    conn = db()
    row = conn.execute("SELECT plan, paid_until FROM accounts WHERE email=?", (email,)).fetchone()
    conn.close()
    until = str(row[1] or "") if row else ""
    day = _parse_day(until)
    paid = bool(day and day >= datetime.now().date())
    return {"paid": paid, "until": until if paid else "", "plan": str(row[0] or "") if row and paid else ""}


def is_paid(email=None):
    email = email or (st.session_state.get("user") or {}).get("email")
    return account_plan(email)["paid"]


def _class_list(raw):
    raw = str(raw or "").strip()
    if not raw:
        return []
    if raw.startswith("["):
        try:
            return [str(x).strip() for x in json.loads(raw) if str(x).strip()]
        except ValueError:
            return [raw]
    return [raw]


def class_cap():
    return 2 if is_paid() else 1


def new_pay_ref():
    return "MK" + secrets.token_hex(3).upper()


def save_payment(email, plan, method, status="pending", provider_id=""):
    pay_id = new_pay_ref()
    conn = db()
    conn.execute(
        "INSERT INTO payments (id, email, plan, amount, method, status, provider_id, created, confirmed) VALUES (?,?,?,?,?,?,?,?,?)",
        (pay_id, email, plan, PAY_PLANS[plan]["amount"], method, status, provider_id, datetime.now().isoformat(timespec="seconds"), ""),
    )
    conn.commit()
    conn.close()
    return pay_id


def payment_row(pay_id):
    conn = db()
    row = conn.execute(
        "SELECT id, email, plan, amount, method, status, provider_id, created, confirmed FROM payments WHERE id=?",
        (pay_id,),
    ).fetchone()
    conn.close()
    return row


def pending_payments():
    conn = db()
    rows = conn.execute(
        "SELECT id, email, plan, amount, method, status, created FROM payments WHERE status=? ORDER BY created DESC",
        ("pending",),
    ).fetchall()
    conn.close()
    return rows


def activate_payment(pay_id):
    row = payment_row(pay_id)
    if not row:
        return False
    email, plan = row[1], row[2]
    if plan not in PAY_PLANS:
        return False
    current = account_plan(email)
    start = datetime.now().date()
    if current["paid"]:
        start = _parse_day(current["until"]) or start
    until = (start + timedelta(days=PAY_PLANS[plan]["days"])).isoformat()
    conn = db()
    conn.execute("UPDATE accounts SET plan=?, paid_until=? WHERE email=?", (plan, until, email))
    conn.execute(
        "UPDATE payments SET status=?, confirmed=? WHERE id=?",
        ("paid", datetime.now().isoformat(timespec="seconds"), pay_id),
    )
    conn.commit()
    conn.close()
    return True


def mark_payment(pay_id, status, provider_id=""):
    conn = db()
    if provider_id:
        conn.execute("UPDATE payments SET status=?, provider_id=? WHERE id=?", (status, provider_id, pay_id))
    else:
        conn.execute("UPDATE payments SET status=? WHERE id=?", (status, pay_id))
    conn.commit()
    conn.close()


def flouci_request(path, payload=None):
    url = "https://developers.flouci.com/api/v2/" + path.lstrip("/")
    data = None if payload is None else json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=data,
        method="GET" if payload is None else "POST",
        headers={
            "Content-Type": "application/json",
            "Authorization": "Bearer " + flouci_public() + ":" + flouci_secret(),
        },
    )
    with urllib.request.urlopen(req, timeout=20) as resp:
        return json.loads(resp.read().decode("utf-8"))


def start_flouci_payment(email, plan):
    pay_id = save_payment(email, plan, "flouci", "pending")
    token = st.session_state.get("_tok") or ""
    back = f"{app_url()}/?s={token}&pay={pay_id}"
    body = {
        "amount": str(PAY_PLANS[plan]["millimes"]),
        "developer_tracking_id": pay_id,
        "accept_card": True,
        "success_link": back,
        "fail_link": back,
        "session_timeout_secs": 1800,
    }
    try:
        res = flouci_request("generate_payment", body)
    except Exception:
        log.exception("flouci generate")
        mark_payment(pay_id, "failed")
        return None
    result = (res or {}).get("result") or {}
    link = result.get("link") or ""
    provider_id = result.get("payment_id") or ""
    if not link or not provider_id:
        mark_payment(pay_id, "failed")
        return None
    mark_payment(pay_id, "pending", provider_id)
    return {"id": pay_id, "link": link, "provider_id": provider_id}


def verify_flouci_payment(pay_id):
    row = payment_row(pay_id)
    if not row:
        return "missing"
    if row[5] == "paid":
        return "paid"
    provider_id = row[6] or ""
    if not provider_id or not flouci_ready():
        return "wait"
    try:
        res = flouci_request("verify_payment/" + provider_id)
    except Exception:
        log.exception("flouci verify")
        return "fail"
    result = (res or {}).get("result") or {}
    status = str(result.get("status") or "").upper()
    amount = int(result.get("amount") or 0)
    tracking = str(result.get("developer_tracking_id") or "")
    if status == "SUCCESS" and amount == PAY_PLANS[row[2]]["millimes"] and tracking == pay_id:
        activate_payment(pay_id)
        return "paid"
    if status in ("PENDING", "STARTED"):
        return "wait"
    return "fail"


def handle_payment_return():
    pay_id = str(st.query_params.get("pay") or "").strip()
    provider_id = str(st.query_params.get("payment_id") or "").strip()
    email = (st.session_state.get("user") or {}).get("email")
    if not email or not pay_id:
        return
    row = payment_row(pay_id)
    if not row or row[1] != email:
        return
    if provider_id and not row[6]:
        mark_payment(pay_id, row[5] or "pending", provider_id)
    status = verify_flouci_payment(pay_id)
    if status == "paid":
        st.session_state["_pay_ok"] = True
        st.session_state["_need_pay"] = False
        try:
            del st.query_params["pay"]
            if "payment_id" in st.query_params:
                del st.query_params["payment_id"]
        except Exception:
            pass
    elif status == "wait":
        st.session_state["_pay_wait"] = pay_id
    elif status == "fail":
        st.session_state["_pay_fail"] = True


def subscription_box(key):
    email = (st.session_state.get("user") or {}).get("email")
    if not email:
        st.info(GUEST_LIMIT_MSG)
        email_box("pay_" + key)
        return
    plan = account_plan(email)
    if plan["paid"]:
        st.success(f"اشتراكك سارٍ حتى {plan['until']}. مكتبك وحدّك الشهري محفوظان.")
    st.markdown(
        '<div class="desk-note"><strong>الاشتراك.</strong> 25 ديناراً للشهر، أو 69 لثلاثة أشهر، أو 199 للسنة الدراسية. مكتبك يبقى محفوظاً.</div>',
        unsafe_allow_html=True,
    )
    chosen = st.radio(
        "مدة الاشتراك",
        ["month", "quarter", "year"],
        format_func=lambda p: f"{PAY_PLANS[p]['label']} · {PAY_PLANS[p]['amount']} ديناراً",
        horizontal=True,
        key=f"pay_plan_{key}",
    )
    if flouci_ready():
        if st.button("ادفع الآن", type="primary", key=f"pay_flouci_{key}", use_container_width=True):
            started = start_flouci_payment(email, chosen)
            if started:
                st.session_state["_pay_link"] = started["link"]
                st.session_state["_pay_wait"] = started["id"]
                st.rerun()
            else:
                st.error("تعذر فتح صفحة الدفع الآن. يمكنك التحويل أو إعادة المحاولة بعد قليل.")
        link = st.session_state.get("_pay_link")
        if link:
            st.link_button("افتح صفحة الدفع", link, use_container_width=True)
            st.caption("بعد الدفع ارجع إلى هذه الصفحة. إن لم يُفتح الحد، اضغط تحقق من الدفع.")
    if transfer_ready():
        st.markdown("**أو حوّل المبلغ ثم اضغط أرسلت التحويل.**")
        st.write(f"صاحب الحساب: {pay_holder()}")
        if pay_rib():
            st.write(f"الحساب البنكي: {pay_rib()}")
        if pay_post():
            st.write(f"الحساب البريدي: {pay_post()}")
        pending = st.session_state.get("_pay_ref")
        if not pending:
            if st.button("جهّز رمز التحويل", key=f"pay_ref_{key}", use_container_width=True):
                st.session_state["_pay_ref"] = save_payment(email, chosen, "transfer", "pending")
                st.rerun()
        else:
            st.info(f"رمز التحويل: {pending}. اكتبه في خانة البيان.")
            if st.button("أرسلت التحويل", key=f"pay_sent_{key}", use_container_width=True):
                st.success("وصل طلبك. نفعّل الاشتراك بعد التأكد من وصول المبلغ. مكتبك محفوظ.")
    if not flouci_ready() and not transfer_ready():
        if st.button("اطلب الاشتراك", type="primary", key=f"pay_ask_{key}", use_container_width=True):
            save_payment(email, chosen, "request", "pending")
            st.success("وصل طلبك. مكتبك محفوظ، ونراسلك لإتمام الدفع.")
        if CONTACT_EMAIL:
            st.caption(f"للدعم: {CONTACT_EMAIL}")
    wait_id = st.session_state.get("_pay_wait")
    if wait_id and st.button("تحقق من الدفع", key=f"pay_check_{key}", use_container_width=True):
        status = verify_flouci_payment(wait_id)
        if status == "paid":
            st.session_state["_pay_ok"] = True
            st.session_state["_need_pay"] = False
            st.session_state["_pay_wait"] = ""
            st.rerun()
        elif status == "wait":
            st.warning("الدفع لم يكتمل بعد. إن كنت قد دفعت، انتظر قليلاً ثم أعد التحقق.")
        else:
            st.error("تعذر تأكيد الدفع. أعد المحاولة أو استعمل التحويل.")


VOICE_LABELS = {"like": "أعجبني", "dislike": "لم يعجبني", "problem": "واجهت مشكلة"}
VOICE_NOTE_MAX = 400
VOICE_DAY_CAP = 5


def save_voice(email, kind, note, named, display_name):
    email = (email or "").strip().lower()
    kind = kind if kind in VOICE_LABELS else ""
    note = (note or "").strip()[:VOICE_NOTE_MAX]
    if not email or not kind:
        return False, "اختر أعجبني أو لم يعجبني أو واجهت مشكلة."
    today = datetime.now().date().isoformat()
    try:
        conn = db()
        n = conn.execute(
            "SELECT COUNT(*) FROM voices WHERE email=? AND created LIKE ?",
            (email, today + "%"),
        ).fetchone()[0]
        if n >= VOICE_DAY_CAP:
            conn.close()
            return False, "وصلت حد رسائل اليوم. مكتبك كما هو، ويمكنك الإرسال غداً."
        conn.execute(
            "INSERT INTO voices (id, email, kind, note, named, display_name, created, reply, replied, seen) VALUES (?,?,?,?,?,?,?,?,?,?)",
            (
                uuid.uuid4().hex,
                email,
                kind,
                note,
                1 if named else 0,
                (display_name or "").strip() if named else "",
                datetime.now().isoformat(timespec="seconds"),
                "",
                "",
                0,
            ),
        )
        conn.commit()
        conn.close()
        try:
            notify_voice_mail(email, kind, note, named, display_name)
        except Exception:
            log.exception("notify_voice_mail")
        return True, ""
    except Exception:
        log.exception("save_voice")
        return False, "تعذر حفظ صوتك الآن. أعد المحاولة بعد قليل."


def my_voices(email):
    email = (email or "").strip().lower()
    if not email:
        return []
    try:
        conn = db()
        rows = conn.execute(
            "SELECT id, kind, note, named, created, reply, replied FROM voices WHERE email=? ORDER BY created DESC LIMIT 8",
            (email,),
        ).fetchall()
        conn.close()
        return rows
    except Exception:
        log.exception("my_voices")
        return []


def admin_voices():
    try:
        conn = db()
        rows = conn.execute(
            "SELECT id, email, kind, note, named, display_name, created, reply, replied FROM voices ORDER BY created DESC LIMIT 40"
        ).fetchall()
        conn.close()
        return rows
    except Exception:
        log.exception("admin_voices")
        return []


def reply_voice(voice_id, reply):
    reply = (reply or "").strip()[:VOICE_NOTE_MAX]
    if not voice_id or not reply:
        return False
    try:
        conn = db()
        conn.execute(
            "UPDATE voices SET reply=?, replied=?, seen=0 WHERE id=?",
            (reply, datetime.now().isoformat(timespec="seconds"), voice_id),
        )
        conn.commit()
        conn.close()
        return True
    except Exception:
        log.exception("reply_voice")
        return False


def mark_voices_seen(email):
    email = (email or "").strip().lower()
    if not email:
        return
    try:
        conn = db()
        conn.execute("UPDATE voices SET seen=1 WHERE email=? AND reply<>''", (email,))
        conn.commit()
        conn.close()
    except Exception:
        log.exception("mark_voices_seen")


def voice_box():
    st.divider()
    st.subheader("صوت الأستاذ")
    st.caption("قل ما أعجبك، أو ما لم يعجبك، أو المشكلة التي واجهتك. تصلنا الرسالة، ونرد عليك هنا. لا تظهر للأساتذة الآخرين.")
    email = (user.get("email") or "").strip().lower()
    if not email:
        st.info("ادخل ببريدك لترسل صوتك ويصلك الرد.")
        return
    if st.session_state.pop("_voice_sent", False):
        st.success("وصل صوتك. مكتبك كما هو.")
    if st.session_state.pop("_voice_clear", False):
        st.session_state["voice_note"] = ""
    kind = st.radio(
        "ماذا تريد أن تقول؟",
        ["like", "dislike", "problem"],
        format_func=lambda k: VOICE_LABELS[k],
        horizontal=True,
        key="voice_kind",
    )
    st.text_area(
        "جملة واحدة إن شئت",
        key="voice_note",
        height=90,
        max_chars=VOICE_NOTE_MAX,
        placeholder="مثال: التصوير صار واضحاً، أو لم أجد درس هذا الأسبوع.",
    )
    named_label = st.radio("الإرسال", ["باسمي", "بلا اسم"], horizontal=True, key="voice_named")
    if st.button("أرسل صوتك", type="primary", key="voice_send", use_container_width=True):
        ok, err = save_voice(
            email,
            kind,
            st.session_state.get("voice_note", ""),
            named_label == "باسمي",
            prof("name"),
        )
        if ok:
            st.session_state["_voice_clear"] = True
            st.session_state["_voice_sent"] = True
            st.rerun()
        else:
            st.error(err)
    rows = my_voices(email)
    if rows:
        st.caption("رسائلك الأخيرة")
        for _id, kind, note, named, created, reply, replied in rows:
            who = "باسمك" if named else "بلا اسم"
            when = (created or "").replace("T", " ")[:16]
            line = f"{VOICE_LABELS.get(kind, kind)} · {who} · {when}"
            st.markdown(f"**{line}**")
            if note:
                st.write(note)
            if reply:
                st.info(f"رد المكتب: {reply}")
        mark_voices_seen(email)


# =====================================================================
# الحد الشهري
# =====================================================================
def _month_key():
    return datetime.now().strftime("%Y-%m")


def _quota_caps():
    u = st.session_state.user
    if u.get("email"):
        if is_paid(u["email"]):
            return {"lesson": LESSON_PAID, "exam": EXAM_PAID, "paper": PAPER_PAID}
        return {"lesson": LESSON_FREE, "exam": EXAM_FREE, "paper": PAPER_FREE}
    return {"lesson": GUEST_LESSON, "exam": GUEST_EXAM, "paper": GUEST_PAPER}


def account_usage(email):
    month = _month_key()
    conn = db()
    row = conn.execute(
        "SELECT lessons_used, exams_used, papers_used, usage_month, grade_class FROM accounts WHERE email=?",
        (email,),
    ).fetchone()
    if not row or (row[3] or "") != month:
        conn.execute(
            "UPDATE accounts SET lessons_used=0, exams_used=0, papers_used=0, usage_month=?, grade_class=? WHERE email=?",
            (month, "", email),
        )
        conn.commit()
        conn.close()
        return {"lesson": 0, "exam": 0, "paper": 0, "grade_class": ""}
    conn.close()
    return {
        "lesson": int(row[0] or 0),
        "exam": int(row[1] or 0),
        "paper": int(row[2] or 0),
        "grade_class": str(row[4] or ""),
    }


def quota_used(kind):
    u = st.session_state.user
    if u.get("email"):
        return account_usage(u["email"]).get(kind, 0)
    return int(st.session_state.get(f"guest_{kind}_used", 0))


def quota_left(kind):
    return max(_quota_caps()[kind] - quota_used(kind), 0)


def require_quota(kind, n=1):
    if not LIMITS_ENABLED:
        return True
    if quota_left(kind) < n:
        if st.session_state.user.get("email"):
            st.session_state["_need_pay"] = True
            st.warning(LIMIT_DAY_MSG)
        else:
            st.warning(GUEST_LIMIT_MSG)
        return False
    if kind == "paper" and st.session_state.user.get("email"):
        locked = _class_list(account_usage(st.session_state.user["email"]).get("grade_class"))
        current = str(st.session_state.get("class_name") or "").strip()
        if current and current not in locked and len(locked) >= class_cap():
            if class_cap() == 1:
                st.warning("تصحيح هذا الشهر لقسم واحد. أكمل القسم الذي بدأته، أو انتظر الشهر القادم.")
            else:
                st.warning("تصحيح هذا الشهر لقسمين. أكمل القسمين اللذين بدأتهما، أو انتظر الشهر القادم.")
            return False
    return True


def consume_quota(kind, n=1):
    if not LIMITS_ENABLED or n <= 0:
        return
    u = st.session_state.user
    if u.get("email"):
        account_usage(u["email"])
        col = {"lesson": "lessons_used", "exam": "exams_used", "paper": "papers_used"}[kind]
        conn = db()
        conn.execute(f"UPDATE accounts SET {col} = {col} + ? WHERE email=?", (n, u["email"]))
        if kind == "paper":
            current = str(st.session_state.get("class_name") or "").strip()
            if current:
                row = conn.execute("SELECT grade_class FROM accounts WHERE email=?", (u["email"],)).fetchone()
                classes = _class_list(row[0] if row else "")
                if current not in classes and len(classes) < class_cap():
                    classes.append(current)
                    conn.execute(
                        "UPDATE accounts SET grade_class=? WHERE email=?",
                        (json.dumps(classes, ensure_ascii=False), u["email"]),
                    )
        conn.commit()
        conn.close()
    else:
        key = f"guest_{kind}_used"
        st.session_state[key] = int(st.session_state.get(key, 0)) + n


def quota_line():
    if not LIMITS_ENABLED:
        return ""
    if not st.session_state.user.get("email"):
        return "تجربة الزائر: جذاذة واحدة، وفرض واحد، وتصحيح حتى 6 أوراق. بعدها يحفظ البريد مكتبك."
    left_l, left_e, left_p = quota_left("lesson"), quota_left("exam"), quota_left("paper")
    paid = account_plan(st.session_state.user["email"])
    if left_l == 0 and left_e == 0 and left_p == 0:
        return LIMIT_DAY_MSG
    bits = []
    if paid["paid"]:
        bits.append(f"اشتراكك سارٍ حتى {paid['until']}.")
    if left_l <= 3:
        bits.append(f"بقي لك {left_l} جذاذات هذا الشهر.")
    if left_e <= 2:
        bits.append(f"بقي لك {left_e} فروض هذا الشهر.")
    if left_p <= 5:
        bits.append(f"بقي لك تصحيح {left_p} أوراق هذا الشهر.")
    if bits:
        return " ".join(bits)
    if paid["paid"]:
        return "هذا الشهر: 30 جذاذة، و15 فرضاً، وتصحيح قسمين في حدود 60 ورقة."
    return "هذا الشهر: 12 جذاذة، و6 فروض، وتصحيح قسم واحد في حدود 30 ورقة."


def require_credit(n=1):
    return require_quota("lesson", n)


# =====================================================================
# ملف الأستاذ
# =====================================================================
GRADES_SECONDARY = ["السابعة أساسي", "الثامنة أساسي", "التاسعة أساسي", "الأولى ثانوي", "الثانية ثانوي", "الثالثة ثانوي", "البكالوريا"]
NO_SECTION_GRADES = ["السابعة أساسي", "الثامنة أساسي", "التاسعة أساسي"]
SECTION_NONE = "— بدون —"
SECTIONS = [SECTION_NONE, "جذع مشترك", "آداب", "رياضيات", "علوم تجريبية", "علوم الإعلامية", "تقنية", "اقتصاد وتصرف", "رياضة"]

PRESET_NONE = "— بدون —"
PRESETS = {
    "الرياضيات والعلوم والفيزياء": {
        "lesson": "أبدأ بنشاط اكتشاف أو مسألة انطلاق، ثم التعريفات والخاصيات (ألخّصها في جدول)، ثم البراهين خطوة بخطوة، ثم أمثلة محلولة، ثم تمارين تطبيقية متدرجة الصعوبة. أكتب الرموز بوضوح (x²، √، π).",
        "exam": "تمارين مستقلة متدرجة الصعوبة، في كل تمرين أسئلة فرعية بنقاطها، وتمرين أو مسألة إدماجية في الأخير. أكتب المعطيات بوضوح، وأدرج جدولاً أو مبياناً عندما يحتاجه السؤال.",
    },
    "التاريخ والجغرافيا": {
        "lesson": "أبدأ بإشكالية، ثم سندات ووثائق (نص تاريخي، خريطة، جدول إحصائي)، ثم تحليل، ثم استنتاج. أذكر التواريخ والأسماء بدقة، وألخّص المقارنات في جداول.",
        "exam": "جزء للمعرفة (تواريخ ومفاهيم)، وجزء لتحليل وثيقة (سند ثم تعليمات)، وجزء للإنتاج الكتابي (فقرة أو تركيب).",
    },
    "التربية المدنية والإسلامية": {
        "lesson": "مدار الاهتمام، ثم وضعية انطلاق، ثم سند، ثم تعليمة وأنشطة، ثم خلاصة، ثم تقييم.",
        "exam": "جزء للمعرفة، وجزء للتطبيق على سند، ووضعية إدماجية في الأخير.",
    },
    "الفلسفة": {
        "lesson": "أبدأ بالإشكالية وطرح المشكل، ثم محاولة الحل: موقف أول ونقده، موقف ثانٍ ونقده، ثم التركيب والخاتمة. أستشهد بأقوال الفلاسفة بين قوسين.",
        "exam": "تحليل نص فلسفي أو معالجة إشكالية: فهم، وتحليل، ومناقشة، وموقف شخصي معلَّل.",
    },
    "اللغات (عربية، فرنسية، إنجليزية)": {
        "lesson": "نص اعتماد، ثم ملاحظة، ثم شرح وتحليل (مفردات وصور بيانية)، ثم قواعد أو بلاغة (ألخّصها في جدول)، ثم تعبير وإنتاج.",
        "exam": "جزء لفهم النص، وجزء للقواعد والصرف والبلاغة، وجزء للإنتاج الكتابي.",
    },
    "الاقتصاد والتصرف": {
        "lesson": "المفاهيم، ثم القوانين والعلاقات، ثم جداول تحليلية، ثم دراسة حالة رقمية، ثم تطبيق عددي.",
        "exam": "جزء للمفاهيم، وجزء للتطبيق العددي (بجداول ومعطيات)، ودراسة حالة في الأخير.",
    },
    "الإعلامية والتكنولوجيا": {
        "lesson": "أبدأ بوضعية مشكل، ثم المفاهيم والتعريفات، ثم أمثلة وخوارزميات أو مخططات، ثم تمارين تطبيقية.",
        "exam": "جزء للمعرفة، وتمارين تطبيقية متدرجة (برمجة أو مخططات أو جداول)، ووضعية إدماجية.",
    },
}

PROFILE_DEFAULTS = {
    "name": "", "school": "المعهد الثانوي", "cycle": "إعدادي وثانوي", "grade": "السابعة أساسي", "section": SECTION_NONE,
    "subject": "", "language": "العربية", "creativity": 0.7,
    "method_lesson": "", "method_exam": "", "method_grading": "", "notes": "",
    "doc_design": "رسمي مؤطر", "grades": ["السابعة أساسي"],
    "lesson_methods": {}, "exam_methods": {}, "grading_methods": {}, "identity_ok": False,
}

def lesson_hints(subject, grade, section=None):
    return lesson_program(subject, grade, section)


SUBJECT_CHOICES = ["— اختر —", "التربية المدنية", "التربية الإسلامية", "اللغة العربية", "اللغة الفرنسية", "اللغة الإنجليزية",
                   "الرياضيات", "علوم الحياة والأرض", "الفيزياء", "التاريخ", "الجغرافيا", "الفلسفة", "الإعلامية",
                   "التكنولوجيا", "الاقتصاد", "التصرف", "التربية التشكيلية", "التربية الموسيقية", "التربية البدنية"]


FRENCH_SECONDARY = {"الرياضيات", "الفيزياء", "علوم الحياة والأرض", "التكنولوجيا", "الإعلامية", "الاقتصاد", "التصرف"}
SUBJECT_FR = {
    "التربية المدنية": "Éducation civique", "التربية الإسلامية": "Éducation islamique", "اللغة العربية": "Arabe",
    "اللغة الفرنسية": "Français", "اللغة الإنجليزية": "Anglais", "الرياضيات": "Mathématiques",
    "علوم الحياة والأرض": "Sciences de la vie et de la Terre", "الفيزياء": "Physique", "التاريخ": "Histoire",
    "الجغرافيا": "Géographie", "الفلسفة": "Philosophie", "الإعلامية": "Informatique", "التكنولوجيا": "Technologie",
    "الاقتصاد": "Économie", "التصرف": "Gestion", "التربية التشكيلية": "Arts plastiques",
    "التربية الموسيقية": "Éducation musicale", "التربية البدنية": "Éducation physique",
}
SUBJECT_EN = {
    "التربية المدنية": "Civic education", "التربية الإسلامية": "Islamic education", "اللغة العربية": "Arabic",
    "اللغة الفرنسية": "French", "اللغة الإنجليزية": "English", "الرياضيات": "Mathematics",
    "علوم الحياة والأرض": "Life and Earth sciences", "الفيزياء": "Physics", "التاريخ": "History",
    "الجغرافيا": "Geography", "الفلسفة": "Philosophy", "الإعلامية": "Computer science",
    "التكنولوجيا": "Technology", "الاقتصاد": "Economics", "التصرف": "Management",
    "التربية التشكيلية": "Visual arts", "التربية الموسيقية": "Music education",
    "التربية البدنية": "Physical education",
}
GRADE_FR = {
    "السابعة أساسي": "7ème année", "الثامنة أساسي": "8ème année", "التاسعة أساسي": "9ème année",
    "الأولى ثانوي": "1ère année", "الثانية ثانوي": "2ème année", "الثالثة ثانوي": "3ème année",
    "البكالوريا": "Baccalauréat",
}
SECTION_FR = {
    "جذع مشترك": "Tronc commun", "آداب": "Lettres", "رياضيات": "Mathématiques",
    "علوم تجريبية": "Sciences expérimentales", "علوم الإعلامية": "Sciences de l'informatique",
    "تقنية": "Technique", "اقتصاد وتصرف": "Économie et gestion", "رياضة": "Sport",
}
GRADE_EN = {
    "السابعة أساسي": "7th year", "الثامنة أساسي": "8th year", "التاسعة أساسي": "9th year",
    "الأولى ثانوي": "1st year", "الثانية ثانوي": "2nd year", "الثالثة ثانوي": "3rd year",
    "البكالوريا": "Baccalaureate",
}
SECTION_EN = {
    "جذع مشترك": "Common core", "آداب": "Arts", "رياضيات": "Mathematics",
    "علوم تجريبية": "Experimental sciences", "علوم الإعلامية": "Computer science",
    "تقنية": "Technical studies", "اقتصاد وتصرف": "Economics and management", "رياضة": "Sport",
}


def suggested_language(subject, grade):
    subject = (subject or "").strip()
    if subject == "اللغة الفرنسية":
        return "الفرنسية"
    if subject == "اللغة الإنجليزية":
        return "الإنجليزية"
    if subject in FRENCH_SECONDARY and grade not in NO_SECTION_GRADES:
        return "الفرنسية"
    return "العربية"


def apply_suggested_language(grade=None):
    if st.session_state.get("pf_language_locked"):
        return
    st.session_state.pf_language = suggested_language(
        st.session_state.get("pf_subject", ""),
        grade or st.session_state.get("prep_grade") or st.session_state.get("pf_grade"),
    )


def lock_language():
    st.session_state.pf_language_locked = True


def pick_subject():
    v = st.session_state.get("subj_pick")
    if v and v != SUBJECT_CHOICES[0]:
        st.session_state["pf_subject"] = v
        st.session_state.pf_language_locked = False
        apply_suggested_language()
    elif v == SUBJECT_CHOICES[0]:
        st.session_state["pf_subject"] = ""


def follow_paper_language(grade=None):
    st.session_state.pf_language_locked = False
    apply_suggested_language(grade)


def pick_current_grade():
    grade = st.session_state.get("pf_grade")
    if grade in GRADES_SECONDARY:
        st.session_state.prep_grade = grade
        st.session_state.exam_grade = grade
    follow_paper_language(grade)


def remember_taught_grade(grade):
    if grade not in GRADES_SECONDARY:
        return
    taught = st.session_state.get("pf_grades")
    if not isinstance(taught, list):
        taught = []
    if grade not in taught:
        st.session_state.pf_grades = list(taught) + [grade]


def usable_hints(hints):
    if not hints:
        return {}
    return {axis: list(lessons) for axis, lessons in hints.items() if lessons}


def shown_hints(subject, grade, section=None):
    return localize_hints(usable_hints(lesson_hints(subject, grade, section)), paper_language_for(grade))


def shown_title(text, grade=None):
    return programme_title(text, paper_language_for(grade))


def _lesson_sig(subject=None, grade=None, section=None):
    subject = prof("subject") if subject is None else subject
    grade = grade or st.session_state.get("prep_grade") or prof("grade")
    section = section or st.session_state.get("prep_section") or SECTION_NONE
    if grade in NO_SECTION_GRADES:
        section = SECTION_NONE
    return f"{subject}|{grade}|{section}"


def _programme_sections(grade):
    if grade in NO_SECTION_GRADES:
        return [SECTION_NONE]
    return list(SECTIONS)


def _match_lesson(hints, title, field=""):
    if not hints or not title:
        return None
    if field:
        for axis, lessons in hints.items():
            if same_title(axis, field) and any(same_title(title, item) for item in (lessons or [])):
                return axis
    for axis, lessons in hints.items():
        if any(same_title(title, item) for item in (lessons or [])):
            return axis
    return None


def _find_lesson_programme(title, field="", subject=None, grade=None, section=None):
    title = str(title or "").strip()
    field = str(field or "").strip()
    if not title:
        return None

    def pack(subj, grd, sec, axis):
        if grd in NO_SECTION_GRADES:
            sec = SECTION_NONE
        return {"subject": subj, "grade": grd, "section": sec, "axis": axis, "lesson": title, "custom": False}

    if subject and grade:
        axis = _match_lesson(usable_hints(lesson_hints(subject, grade, section)), title, field)
        if axis:
            return pack(subject, grade, section or SECTION_NONE, shown_title(axis, grade))
    found = []
    seen = set()
    for subj in SUBJECT_CHOICES[1:]:
        for grd in GRADES_SECONDARY:
            for sec in _programme_sections(grd):
                axis = _match_lesson(usable_hints(lesson_hints(subj, grd, sec)), title, field)
                if not axis:
                    continue
                key = (subj, grd, title)
                if key in seen:
                    continue
                seen.add(key)
                found.append(pack(subj, grd, sec, shown_title(axis, grd)))
                break
    return found[0] if len(found) == 1 else None


def _focus_lesson_programme(subject, grade, section):
    if subject in SUBJECT_CHOICES:
        st.session_state.pf_subject = subject
        st.session_state.subj_pick = subject
    if grade in GRADES_SECONDARY:
        st.session_state.prep_grade = grade
        st.session_state.pf_grade = grade
        st.session_state.exam_grade = grade
        remember_taught_grade(grade)
    if grade in NO_SECTION_GRADES:
        section = SECTION_NONE
    elif section in SECTIONS:
        st.session_state.prep_section = section
        st.session_state.pf_section = section
    if not st.session_state.get("pf_language_locked"):
        apply_suggested_language(grade)
    return section


def _apply_draft_programme(draft):
    if not isinstance(draft, dict):
        return
    saved = draft.get("_programme") if isinstance(draft.get("_programme"), dict) else None
    if not (saved and saved.get("subject") and saved.get("grade") and saved.get("lesson")):
        saved = _find_lesson_programme(draft.get("title"), draft.get("field"))
    if not saved:
        return
    section = _focus_lesson_programme(saved.get("subject"), saved.get("grade"), saved.get("section") or SECTION_NONE)
    sig = _lesson_sig(saved.get("subject"), saved.get("grade"), section)
    axis = shown_title(saved.get("axis") or "", saved.get("grade"))
    lesson = shown_title(saved.get("lesson") or "", saved.get("grade"))
    if axis:
        st.session_state[f"prep_axis_pick|{sig}"] = axis
    if axis and lesson:
        st.session_state[f"prep_lesson_pick|{sig}|{axis}"] = lesson
    st.session_state._lesson_built = {
        "axis": axis, "lesson": lesson, "custom": bool(saved.get("custom")), "sig": sig,
    }


def pick_prep_grade():
    grade = st.session_state.get("prep_grade")
    if grade in GRADES_SECONDARY:
        st.session_state.pf_grade = grade
        st.session_state.exam_grade = grade
        remember_taught_grade(grade)
    follow_paper_language(grade)


def pick_exam_grade():
    grade = st.session_state.get("exam_grade")
    if grade in GRADES_SECONDARY:
        st.session_state.pf_grade = grade
        st.session_state.prep_grade = grade
        remember_taught_grade(grade)
        if grade not in NO_SECTION_GRADES and st.session_state.get("exam_section") in SECTIONS:
            st.session_state.pf_section = st.session_state.exam_section
    follow_paper_language(grade)


def prof(k):
    return st.session_state.get(f"pf_{k}", PROFILE_DEFAULTS[k])


def grade_label():
    g, sec = prof("grade"), prof("section")
    if g in NO_SECTION_GRADES or sec in ("", SECTION_NONE):
        return g
    return f"{g} {sec}"


def paper_subject(lang=None):
    subject = prof("subject") or "........"
    lang = lang or prof("language")
    if lang == "الفرنسية":
        return SUBJECT_FR.get(subject, subject)
    if lang == "الإنجليزية":
        return SUBJECT_EN.get(subject, subject)
    return subject


def paper_grade(lang=None):
    lang = lang or prof("language")
    if lang == "العربية":
        return grade_label()
    grades = GRADE_FR if lang == "الفرنسية" else GRADE_EN
    sections = SECTION_FR if lang == "الفرنسية" else SECTION_EN
    g, sec = prof("grade"), prof("section")
    out = grades.get(g, g)
    if g not in NO_SECTION_GRADES and sec not in ("", SECTION_NONE):
        out = f"{out} {sections.get(sec, sec)}"
    return out


def identity_ready():
    name = str(prof("name") or "").strip()
    school = str(prof("school") or "").strip()
    if not name or not school:
        return False
    if st.session_state.get("pf_identity_ok"):
        return True
    return school != PROFILE_DEFAULTS["school"]


def identity_before_download(key):
    if identity_ready():
        return True
    st.markdown(
        """<div class="paper-card">
        <div class="paper-kicker">قبل التحميل</div>
        <h3>اكتب اسمك واسم المعهد.</h3>
        <p>يظهران على الورقة. بعد ذلك يبقى التحميل متاحاً، ويمكنك تعديلهما.</p>
        </div>""",
        unsafe_allow_html=True,
    )
    name = st.text_input("الاسم واللقب", key=f"dl_name_{key}")
    school = st.text_input("المعهد أو المدرسة", key=f"dl_school_{key}")
    if st.button("احفظ الاسم والمعهد", type="primary", key=f"dl_id_save_{key}", use_container_width=True):
        if save_identity(name, school):
            st.rerun()
        else:
            st.warning("اكتب الاسم واسم المعهد.")
    return False


def apply_pending_identity():
    pending = st.session_state.pop("_pending_identity", None)
    if not pending:
        return
    name, school = pending
    st.session_state.pf_name = name
    st.session_state.pf_school = school
    st.session_state.pf_identity_ok = True


def save_identity(name, school):
    name = (name or "").strip()
    school = (school or "").strip()
    if not name or not school:
        return False
    st.session_state._pending_identity = (name, school)
    email = (st.session_state.get("user") or {}).get("email")
    if email:
        data = {k: st.session_state.get(f"pf_{k}", PROFILE_DEFAULTS[k]) for k in PROFILE_DEFAULTS}
        data["name"] = name
        data["school"] = school
        save_profile(email, data)
    return True


def paper_language_for(grade=None):
    if st.session_state.get("pf_language_locked"):
        return prof("language")
    return suggested_language(prof("subject"), grade or prof("grade"))


def init_profile_state():
    if st.session_state.get("pf_init"):
        return
    u = st.session_state.user
    saved = get_profile(u["email"]) if u["email"] else {}
    for k, default in PROFILE_DEFAULTS.items():
        v = saved.get(k, default)
        if k == "name" and not v:
            v = u["display"] if u["email"] else ""
        if k == "grades" and not isinstance(v, list):
            v = [saved.get("grade") or PROFILE_DEFAULTS["grade"]]
        if k in ("lesson_methods", "exam_methods", "grading_methods") and not isinstance(v, dict):
            v = {}
        if k == "identity_ok":
            v = bool(v) or bool(str(saved.get("name") or "").strip() and str(saved.get("school") or "").strip()
                                and str(saved.get("school") or "").strip() != PROFILE_DEFAULTS["school"])
        st.session_state.setdefault(f"pf_{k}", v)
    if not st.session_state.get("pf_grades"):
        st.session_state.pf_grades = [st.session_state.get("pf_grade") or PROFILE_DEFAULTS["grade"]]
    st.session_state.pf_init = True


def doc_meta():
    return {
        "school": prof("school"), "teacher": prof("name") or st.session_state.user["display"],
        "subject": paper_subject(), "grade": paper_grade(),
    }


def safe_name(s):
    return re.sub(r"[^\w\-]+", "_", s, flags=re.UNICODE).strip("_") or "file"


def _plain_text(s):
    s = re.sub(r"<[^>]+>", " ", str(s or ""))
    return re.sub(r"\s+", " ", s).strip()


# =====================================================================
# الـ prompts (تُبنى من ملف الأستاذ)
# =====================================================================
def exam_method_key(subject=None, grade=None, section=None):
    subject = (subject if subject is not None else prof("subject")) or ""
    grade = grade or st.session_state.get("exam_grade") or prof("grade")
    section = section if section is not None else (st.session_state.get("exam_section") or prof("section") or SECTION_NONE)
    if grade in NO_SECTION_GRADES:
        section = SECTION_NONE
    return f"{subject}|{grade}|{section}"


def subject_exam_preset(subject):
    subject = (subject or "").strip()
    groups = {
        "الرياضيات والعلوم والفيزياء": {"الرياضيات", "علوم الحياة والأرض", "الفيزياء"},
        "التاريخ والجغرافيا": {"التاريخ", "الجغرافيا"},
        "التربية المدنية والإسلامية": {"التربية المدنية", "التربية الإسلامية"},
        "الفلسفة": {"الفلسفة"},
        "اللغات (عربية، فرنسية، إنجليزية)": {"اللغة العربية", "اللغة الفرنسية", "اللغة الإنجليزية"},
        "الاقتصاد والتصرف": {"الاقتصاد", "التصرف"},
        "الإعلامية والتكنولوجيا": {"الإعلامية", "التكنولوجيا"},
    }
    for name, subjects in groups.items():
        if subject in subjects:
            return PRESETS[name]["exam"]
    return ""


def current_lesson_method():
    methods = prof("lesson_methods")
    if not isinstance(methods, dict):
        methods = {}
    saved = str(methods.get(exam_method_key(
        prof("subject"),
        st.session_state.get("prep_grade") or prof("grade"),
        st.session_state.get("prep_section") or prof("section") or SECTION_NONE,
    )) or "").strip()
    if saved:
        return saved
    return prof("method_lesson").strip()


def save_lesson_method(text):
    text = (text or "").strip()
    if not text:
        return
    methods = dict(prof("lesson_methods") or {})
    methods[exam_method_key(
        prof("subject"),
        st.session_state.get("prep_grade") or prof("grade"),
        st.session_state.get("prep_section") or prof("section") or SECTION_NONE,
    )] = text
    st.session_state.pf_lesson_methods = methods
    email = (st.session_state.get("user") or {}).get("email")
    if email:
        save_profile(email, {k: st.session_state.get(f"pf_{k}", PROFILE_DEFAULTS[k]) for k in PROFILE_DEFAULTS})


def lesson_edit_lines():
    lines = []
    for message in st.session_state.get("messages_lesson") or []:
        if message.get("role") != "user":
            continue
        text = str(message.get("content") or "").strip()
        if text and not text.startswith("ابنِ جذاذة"):
            lines.append(text)
    return lines[-3:]


def summarize_lesson_method(draft):
    lines = ["طريقة هذه الجذاذة، للمراجعة قبل الحفظ:"]
    for block in (draft or {}).get("lesson_blocks") or []:
        heading = str(block.get("heading") or "").strip()
        if heading:
            lines.append(f"- {heading}")
    edits = lesson_edit_lines()
    if len(edits) >= 2:
        lines.append("تعديلات طلبها الأستاذ بعد المسودة:")
        lines.extend(f"- {item[:140]}" for item in edits)
    elif edits:
        lines.append("تعديل طلبه الأستاذ: " + edits[-1][:160])
    lines.append("أحافظ على هذا الترتيب في الحصص القادمة. القرار يبقى للأستاذ.")
    return "\n".join(lines)


def current_exam_method():
    methods = prof("exam_methods")
    if not isinstance(methods, dict):
        methods = {}
    saved = str(methods.get(exam_method_key()) or "").strip()
    if saved:
        return saved
    general = prof("method_exam").strip()
    if general:
        return general
    return subject_exam_preset(prof("subject"))


def save_exam_method(text):
    text = (text or "").strip()
    if not text:
        return
    methods = dict(prof("exam_methods") or {})
    methods[exam_method_key()] = text
    st.session_state.pf_exam_methods = methods
    email = (st.session_state.get("user") or {}).get("email")
    if email:
        save_profile(email, {k: st.session_state.get(f"pf_{k}", PROFILE_DEFAULTS[k]) for k in PROFILE_DEFAULTS})


def current_grading_method():
    methods = prof("grading_methods")
    if not isinstance(methods, dict):
        methods = {}
    saved = str(methods.get(exam_method_key()) or "").strip()
    if saved:
        return saved
    return prof("method_grading").strip()


def saved_grading_method():
    methods = prof("grading_methods")
    if not isinstance(methods, dict):
        return ""
    return str(methods.get(exam_method_key()) or "").strip()


def save_grading_method(text):
    text = (text or "").strip()
    if not text:
        return
    methods = dict(prof("grading_methods") or {})
    methods[exam_method_key()] = text
    st.session_state.pf_grading_methods = methods
    email = (st.session_state.get("user") or {}).get("email")
    if email:
        save_profile(email, {k: st.session_state.get(f"pf_{k}", PROFILE_DEFAULTS[k]) for k in PROFILE_DEFAULTS})


def draft_barem_text(draft):
    lines = []
    for i, (_, q) in enumerate(all_questions(draft), 1):
        lines.append(f"{i}. {q['text']} ({float(q['points']):g} ن)\n{q.get('answer') or '—'}")
    return "\n\n".join(lines)


def summarize_exam_method(draft):
    lines = ["طريقة هذا الفرض، للمراجعة قبل الحفظ:"]
    for part in draft.get("parts") or []:
        questions = part.get("questions") or []
        total = round(sum(float(q.get("points") or 0) for q in questions), 2)
        lines.append(f"- {part.get('title') or 'جزء'}: {len(questions)} أسئلة، {total:g} نقطة.")
    lines.append("أحافظ على هذا الترتيب وتوزيع النقاط، وأكتب سلّم الإصلاح عنصراً بعنصر.")
    return "\n".join(lines)


def method_text(kind):
    if kind == "exam":
        method = current_exam_method()
    elif kind == "lesson":
        method = current_lesson_method()
    else:
        method = prof(f"method_{kind}").strip()
    notes = prof("notes").strip()
    out = method or "لم يحدد الأستاذ طريقة بعد: اقترح هيكلاً بسيطاً مناسباً لمادته وأخبره به ليعدّله."
    if notes:
        out += f"\nملاحظات خاصة: {notes}"
    return out


def lesson_system():
    draft = st.session_state.get("draft_lesson")
    return f"""أنت مساعد تربوي يعمل مع أستاذ(ة) {prof('name') or 'الأستاذ'} في مادة {prof('subject') or '(غير محددة)'} لمستوى {grade_label()} (المنهج التونسي). لغة المحتوى: {prof('language')}. اكتب الجذاذة كاملة بهذه اللغة فقط، ولا تخلط لغة أخرى.

طريقة الأستاذ في التحضير:
{method_text('lesson')}

مهمتك: تحاور الأستاذ ثم تبني «مسودة جذاذة» منظمة: عنوان الدرس، مدار الاهتمام (أو المحور)، وكتل (عنوان فرعي + محتوى فعلي).

القواعد:
1. اكتب المحتوى الفعلي مباشرة (نصوص، أسئلة، أنشطة، أمثلة)، ولا تكتب أبداً «يقوم المعلم بـ» أو «يطرح الأستاذ».
2. إن أعطاك الأستاذ عنوان الدرس، أبقِ هذا العنوان كما هو في title، وابنِ المسودة من المنهاج المناسب لمادته ومستواه، واطلب منه مراجعتها. إن رفع صفحات أو نصاً فالتزم بما فيها ولا تنقل منه ما ليس في المصدر. إن نقص عنوان الدرس فاسأله في reply وأعد draft = null.
   ابنِ الجذاذة على هذا القالب ما لم يطلب الأستاذ غير ذلك: الأهداف، التمهيد، الأنشطة، التقويم، الزمن، الموارد. كل عنصر كتلة مستقلة بعنوان واضح.
   مدة الحصة: {st.session_state.get("prep_duration") or "55 دقيقة"}. وزّع زمن الأنشطة والتمهيد والتقويم بحيث يساوي مجموعها مدة الحصة، واكتب الزمن أمام كل مرحلة.
3. عند أي طلب تعديل (أضف/احذف/غيّر/اختصر) عدّل المسودة الحالية وأعدها كاملة في draft.
4. اجعل المستوى مناسباً لتلاميذ {grade_label()}، ولا تخلط بين مستويين.
5. تحقق داخلياً من دقة المعلومات قبل الإجابة، ولا تكتب هذه المراجعة.
6. في reply جملة أو جملتان فقط: ما فعلته أو ما تحتاجه. لا تكرر المسودة في reply.
7. التنسيق داخل content: استعمل **العريض** والقوائم (- عنصر) والعناوين (# عنوان)، وجداول Markdown (| عمود | عمود |) عند الحاجة لتلخيص خاصيات أو مقارنات. كل ذلك يظهر منسقاً في Word.
8. اكتب كل الأرقام بالشكل 0 1 2 3 4 5 6 7 8 9، حتى إذا كانت لغة الجذاذة العربية. لا تستعمل ٠١٢٣٤٥٦٧٨٩.

المسودة الحالية:
{json.dumps(draft, ensure_ascii=False) if draft else 'لا توجد بعد.'}"""


def exam_system(exam_title, total):
    draft = st.session_state.get("draft_exam")
    return f"""أنت مساعد تربوي يعمل مع أستاذ(ة) {prof('name') or 'الأستاذ'} (مادة {prof('subject') or '(غير محددة)'}، مستوى {grade_label()}، المنهج التونسي) لبناء «{exam_title}» بلغة {prof('language')}. اكتب الفرض وسلّم الإصلاح كاملين بهذه اللغة فقط، ولا تخلط لغة أخرى.

طريقة الأستاذ في الامتحانات:
{method_text('exam')}

مهمتك: تحاور الأستاذ ثم تبني مسودة امتحان قابلة للتعديل. أجزاء الامتحان (عددها وعناوينها وتوزيع نقاطها) يحددها الأستاذ بنفسه، ولا هيكل مفروضاً عليه.

القواعد:
1. إن لم يحدد الأستاذ بعد مواضيع الامتحان أو مصدر الأسئلة (درس، صورة، موضوع)، فاسأله في reply وأعد draft = null. لا تخترع أسئلة عامة لا علاقة بدروسه.
2. إن حدد المواضيع، فابنِ الفرض كاملاً ومعه سلّم إصلاح كل سؤال. إن لم يحدد الأجزاء، استعمل طريقة الأستاذ المحفوظة أو هيكلاً مناسباً لمادته، وأخبره في reply بما اخترت ليعدّله. ورقة التلميذ بلا أجوبة. لا تنسخ أسئلة فرض سابق إن ظهرت في المصدر: المصدر إمّا درس الفرض أو طريقة الأستاذ.
3. مجموع نقاط كل الأسئلة = {total:g} بالضبط (من إعدادات الفرض)، والنقاط من مضاعفات 0.25.
4. لكل سؤال: text (نص السؤال فقط، بلا ترقيم ولا نقاط)، points، level (معرفة/تطبيق/تحليل)، objective (الهدف التعلمي)، lines (عدد أسطر مساحة الإجابة من 0 إلى 12، متناسب مع النقاط وطول الجواب المتوقع، و0 للاختيار من متعدد). title في المسودة هو عنوان موضوع الفرض.
   answer هو سلّم إصلاح يكتبه أستاذ تونسي للتصحيح، لا ملخصاً عاماً:
   - عناصر الإجابة، كل عنصر في سطر يبدأ بـ «-»، وأمامه نقاطه بين قوسين مثل (0.5) أو (1).
   - مجموع نقاط العناصر = points بالضبط، والنقاط من مضاعفات 0.25.
   - سطر «يُقبل:» لما يُعدّ صحيحاً ولو اختلفت الصياغة، وسطر «لا يُقبل:» للخطأ الذي يُصفّر العنصر.
   - في الأسئلة العددية: الناتج والوحدة، والخطوات التي تُحتسب والتي لا تُحتسب.
   - لا تكتب «إجابة نموذجية» بلا توزيع نقاط.
5. عند أي طلب تعديل (أضف سؤالاً/احذف/غيّر النقاط/بدّل الجزء) عدّل المسودة الحالية وأعدها كاملة في draft مع الحفاظ على المجموع {total:g}. إن أخلّ الطلب بالمجموع فعدّل نقاطاً أخرى وأخبره بذلك.
6. الأسئلة مناسبة لمستوى {grade_label()} وتغطي مستويات معرفية متنوعة.
7. تحقق داخلياً من صحة الأسئلة والإصلاح، ولا تكتب هذه المراجعة.
8. في reply جملتان على الأكثر: ما فعلته أو سؤالك. لا تكرر نص الامتحان.
9. الجداول: عندما يحتاج السؤال إلى جدول (معطيات، جدول قيم، جدول إحصائي...) فاكتبه داخل text بصيغة جدول Markdown (| عمود | عمود |) وسطر الفاصل (|---|---|)، فيظهر في ورقة Word جدولاً حقيقياً. والنقاط والترقيم لا تدخل في text.
10. المبيانات: عندما يحتاج السؤال إلى سند بياني فاستعمل الحقل chart (kind: bar/line/pie، title، x_label، y_label، labels، values) بأرقام قدّمها الأستاذ أو أرقام معروفة وصحيحة. لا تخترع إحصاءات وأرقاماً واقعية. وإن لم يحتج السؤال إلى مبيان فاجعل chart = null.
11. الرموز الرياضية والعلمية: اكتبها نصاً واضحاً يظهر في Word (x²، √، π، ≤، →...).
12. اكتب كل الأرقام بالشكل 0 1 2 3 4 5 6 7 8 9، حتى إذا كانت لغة الفرض العربية. لا تستعمل ٠١٢٣٤٥٦٧٨٩. النقاط والمجموع والتاريخ والمدة كذلك.

المسودة الحالية:
{json.dumps(draft, ensure_ascii=False) if draft else 'لا توجد بعد.'}"""


# =====================================================================
# ورشة المحادثة
# =====================================================================
GREETINGS = {
    "lesson": "المسودة بين يديك. اطلب تعديلاً إن شئت: أضف، احذف، غيّر، اختصر. القرار يبقى لك.",
    "exam": "الفرض وسلّمه بين يديك. اطلب تعديلاً إن شئت: سؤال، نقاط، أو عنصر في الإصلاح. القرار يبقى لك.",
}


def reset_chat(kind):
    st.session_state[f"chat_id_{kind}"] = str(uuid.uuid4())
    st.session_state[f"messages_{kind}"] = [{"role": "assistant", "content": GREETINGS[kind], "images": []}]
    st.session_state[f"draft_{kind}"] = None
    st.session_state[f"ver_{kind}"] = st.session_state.get(f"ver_{kind}", 0) + 1
    st.session_state.pop("exam_b", None)
    if kind == "lesson":
        st.session_state._lesson_resume_done = True
        st.session_state.pop("_lesson_resumed_title", None)
    if kind == "exam":
        st.session_state._exam_resume_done = True
        st.session_state.pop("_exam_resumed_title", None)


def load_chat(chat_id, kind):
    st.session_state[f"chat_id_{kind}"] = chat_id
    st.session_state[f"messages_{kind}"] = [{"role": "assistant", "content": GREETINGS[kind], "images": []}] + load_chat_history(chat_id)
    st.session_state[f"draft_{kind}"] = load_draft(chat_id)
    st.session_state[f"ver_{kind}"] = st.session_state.get(f"ver_{kind}", 0) + 1
    st.session_state.pop("exam_b", None)
    if kind == "lesson":
        _apply_draft_programme(st.session_state.get("draft_lesson"))
    if kind == "exam":
        st.session_state.exam_note = str((st.session_state.get("draft_exam") or {}).get("teacher_note") or "")


def remove_chat(chat_id, kind):
    delete_chat(chat_id)
    if st.session_state.get(f"chat_id_{kind}") == chat_id:
        reset_chat(kind)


def build_api_messages(messages, system):
    out = [{"role": "system", "content": system}]
    for m in messages:
        if m["role"] == "assistant":
            if m.get("content"):
                out.append({"role": "assistant", "content": m["content"]})
        elif m["role"] == "source":
            out.append({"role": "user", "content": "[نص مستخرج من صورة رفعها الأستاذ]\n" + m["content"]})
        elif m.get("content"):
            out.append({"role": "user", "content": m["content"]})
    return out


def render_message(m):
    if m["role"] == "source":
        with st.chat_message("assistant", avatar="📎"):
            with st.expander("📎 النص المستخرج من الصورة (تأكد من صحته)"):
                st.text(m["content"])
        return
    with st.chat_message(m["role"]):
        if m.get("content"):
            st.markdown(m["content"])
        for b in m.get("images", []):
            st.image(b, width=260)


def run_turn(kind, text, raw_files, system_fn, turn_cls, temperature, bill=False):
    mk, ik, dk = f"messages_{kind}", f"chat_id_{kind}", f"draft_{kind}"
    if bill and not require_quota(kind):
        if kind == "lesson":
            st.session_state.pop("_lesson_pending_progress", None)
        return
    files = [shrink(f.getvalue()) for f in raw_files if is_image_name(f.name)]
    doc_texts = [(f.name, read_any(f.name, f.getvalue())) for f in raw_files if not is_image_name(f.name)]

    chat_id = st.session_state[ik]
    owner = st.session_state.user["owner"]
    ensure_chat(chat_id, owner, kind)
    maybe_set_title(chat_id, text or (doc_texts[0][0] if doc_texts else "صورة مرفقة"))

    user_msg = {"role": "user", "content": text, "images": files}
    st.session_state[mk].append(user_msg)
    save_message(chat_id, "user", text, files[0] if files else None)
    for extra in files[1:]:
        save_message(chat_id, "user", "", extra)

    work = st.spinner("أبني المسودة على طريقتك..." if kind == "lesson" else "جاري العمل...")
    with work:
        try:
            for dn, dt in doc_texts:
                if not dt:
                    st.warning(f"تعذرت قراءة الملف «{dn}». جرّب صورة أوضح أو صيغة أخرى.")
                    continue
                smsg = {"role": "source", "content": f"[ملف: {dn}]\n{dt}", "images": []}
                st.session_state[mk].append(smsg)
                save_message(chat_id, "source", smsg["content"])
            for img in files:
                src = ocr_image(img)
                if looks_like_refusal(src) or not src.strip():
                    st.warning("تعذرت قراءة إحدى الصور. جرّب صورة أوضح (إضاءة جيدة، الصفحة كاملة، دون تصوير شاشة).")
                    continue
                smsg = {"role": "source", "content": src, "images": []}
                st.session_state[mk].append(smsg)
                save_message(chat_id, "source", src)
            turn = parse_structured(build_api_messages(st.session_state[mk], system_fn()), turn_cls, temperature)
        except Exception as e:
            log.exception("turn failed")
            if kind == "lesson":
                st.session_state.pop("_lesson_pending_progress", None)
            st.error(friendly_error(e))
            return
    reply = turn.reply.strip() or "تم."
    st.session_state[mk].append({"role": "assistant", "content": reply, "images": []})
    save_message(chat_id, "assistant", reply)
    if turn.draft is None and kind == "lesson":
        st.session_state.pop("_lesson_pending_progress", None)
    if turn.draft is not None:
        data = turn.draft.model_dump()
        if kind == "lesson":
            pending = st.session_state.get("_lesson_pending_progress") or {}
            if isinstance(pending, dict):
                official = str(pending.get("lesson") or "").strip()
                axis = str(pending.get("axis") or "").strip()
                if not pending.get("custom") and official:
                    data["title"] = official
                    if axis and not is_generic_axis(axis):
                        data["field"] = axis
                _grade = st.session_state.get("prep_grade") or prof("grade")
                _section = st.session_state.get("prep_section") or SECTION_NONE
                if _grade in NO_SECTION_GRADES:
                    _section = SECTION_NONE
                data["_programme"] = {
                    "subject": prof("subject"),
                    "grade": _grade,
                    "section": _section,
                    "axis": axis,
                    "lesson": official,
                    "custom": bool(pending.get("custom")),
                }
        st.session_state[dk] = data
        st.session_state[f"ver_{kind}"] = st.session_state.get(f"ver_{kind}", 0) + 1
        st.session_state.pop("exam_b", None)
        save_draft(chat_id, kind, data)
        if kind == "lesson":
            _commit_pending_lesson_progress()
        if kind in ("lesson", "exam") and data.get("title"):
            conn = db()
            conn.execute("UPDATE chats SET title=? WHERE id=?", (str(data["title"]).strip()[:35], chat_id))
            conn.commit()
            conn.close()
        if bill and kind in ("lesson", "exam"):
            consume_quota(kind)
    st.rerun()


def workshop(kind, placeholder, system_fn, turn_cls, temperature, handle_forced=True):
    mk = f"messages_{kind}"
    _chat_cam = f"chat_{kind}"
    _attach_open = bool(st.session_state.get(f"_shots_{_chat_cam}"))
    with st.expander("📸 صوّر صفحة أو أرفق أي ملف", expanded=_attach_open):
        st.caption("اضغط «صوّر الصفحة» وضع الورقة داخل الإطار. تحتها صور وملفات.")
        grabbed = capture_sources(_chat_cam, file_label="📁 أو اختر صورة أو ملفاً من الجهاز")
        if st.button("أرفقها وابنِ عليها", key=f"attach_{kind}", type="primary", use_container_width=True):
            if not grabbed:
                st.warning("صوّر صفحة أو اختر ملفاً أولاً.")
            else:
                st.session_state[f"force_turn_{kind}"] = (
                    "هذه صفحات أرفقتها. استخرج محتواها وابنِ عليه وفق طريقتي.",
                    grabbed,
                )
                st.session_state[f"bill_turn_{kind}"] = True
                st.session_state[f"_shots_chat_{kind}"] = []
                st.rerun()
    box = st.container(height=280, border=True)
    with box:
        for m in st.session_state[mk]:
            render_message(m)
    prompt = st.chat_input(placeholder, accept_file="multiple", key=f"input_{kind}")
    forced = st.session_state.pop(f"force_turn_{kind}", None) if handle_forced else None
    if not prompt and not forced:
        return
    if forced:
        text, raw_files = forced
    else:
        text = getattr(prompt, "text", None)
        if text is None:
            text = str(prompt)
        text = text.strip()
        raw_files = norm_files(list(getattr(prompt, "files", None) or []), IMG_TYPES + DOC_TYPES)
    bill = bool(st.session_state.pop(f"bill_turn_{kind}", False)) or not st.session_state.get(f"draft_{kind}")
    run_turn(kind, text, raw_files, system_fn, turn_cls, temperature, bill=bill)


# =====================================================================
# المعاينات
# =====================================================================
def chat_images(kind):
    return [b for m in st.session_state[f"messages_{kind}"] for b in m.get("images", [])]


def accent_for(kind):
    apply_design()
    return ACCENT["name"]


def color_picker_ui(kind):
    st.caption(f"تصميم الورقة الحالي: {st.session_state.get('pf_doc_design', 'رسمي مؤطر')}. غيّره من القائمة الجانبية.")



def make_deck(d, lang):
    """يحوّل الجذاذة إلى شرائح عرض قصيرة للتلاميذ."""
    system = f"""أنت أستاذ يحوّل جذاذة درس إلى شرائح عرض للتلاميذ على شاشة القسم. اللغة: {lang}.
القواعد: من 6 إلى 14 شريحة. لكل شريحة عنوان قصير و2 إلى 5 نقاط، وكل نقطة أقل من 12 كلمة.
لا تنقل نص الجذاذة حرفياً بل لخّصه بعبارات واضحة للتلاميذ. لا تضف معلومات غير موجودة في الجذاذة.
ابدأ بشريحة أهداف الدرس إن وُجدت في الجذاذة، وأنهِ بخلاصة أو تقويم إن وُجد فيها."""
    return parse_structured([{"role": "system", "content": system},
                             {"role": "user", "content": json.dumps(d, ensure_ascii=False)}],
                            SlideDeck, 0.3, kind="text", effort="low")


def build_slides_html(deck, lang, meta, accent=None, drawing_png=None):
    """صفحة HTML واحدة مستقلة لعرض الشرائح (تعمل بلا إنترنت)."""
    import html as _h
    rtl = lang == "العربية"
    apply_design()
    col = "#" + ACCENT_COLORS[ACCENT["name"]][0] if ACCENT["name"] in ACCENT_COLORS else "#1A2744"
    e = lambda x: _h.escape(western_digits(x))
    sub = " — ".join(x for x in (meta.get("subject"), meta.get("grade")) if x)
    who = " | ".join(x for x in (meta.get("teacher"), meta.get("school")) if x)
    parts = [f"<section class='s t'><h1>{e(deck['title'])}</h1><p>{e(sub)}</p><p class='m'>{e(who)}</p></section>"]
    if drawing_png:
        draw_title = "رسم الحصة" if lang == "العربية" else ("Schéma de la leçon" if lang == "الفرنسية" else "Lesson drawing")
        src = "data:image/png;base64," + base64.b64encode(drawing_png).decode("ascii")
        parts.append(f"<section class='s'><h2>{e(draw_title)}</h2><img src='{src}' alt=''></section>")
    for sl in deck["slides"]:
        li = "".join(f"<li>{e(b)}</li>" for b in sl["bullets"])
        parts.append(f"<section class='s'><h2>{e(sl['heading'])}</h2><ul>{li}</ul></section>")
    body = "\n".join(parts)
    return f"""<!doctype html><html lang="{'ar' if rtl else 'fr'}" dir="{'rtl' if rtl else 'ltr'}"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>{e(deck['title'])}</title>
<style>
:root{{--bg:#fff;--fg:#14202b;--ac:{col};--mu:#5b6b7a}}
body.dark{{--bg:#0f1720;--fg:#f2f6fa;--mu:#9fb0c0}}
*{{box-sizing:border-box}}html,body{{margin:0;height:100%;width:100%;max-width:100%;overflow:hidden;background:var(--bg);color:var(--fg);
font-family:'Segoe UI','Noto Naskh Arabic','Noto Sans Arabic',Tahoma,Arial,sans-serif}}
.s{{display:none;height:100%;width:100%;max-width:100%;overflow:hidden;padding:6vh 6vw 16vh;flex-direction:column;justify-content:center;gap:3vh}}
.s.on{{display:flex}}
.s h1{{font-size:clamp(28px,6.4vw,92px);margin:0;color:var(--ac);line-height:1.25;overflow-wrap:anywhere}}
.s h2{{font-size:clamp(24px,4.6vw,66px);margin:0 0 2vh;color:var(--ac);border-bottom:4px solid var(--ac);padding-bottom:1.5vh;line-height:1.3;overflow-wrap:anywhere}}
.s p{{font-size:clamp(18px,3vw,42px);margin:0;overflow-wrap:anywhere}}.s p.m{{color:var(--mu);font-size:clamp(15px,2.2vw,30px)}}
.s ul{{margin:0;padding-inline-start:1.1em;font-size:clamp(18px,3.4vw,52px);line-height:1.5}}
.s li{{margin-bottom:1.4vh;overflow-wrap:anywhere}}.s.t{{align-items:center;text-align:center}}
.s img{{max-width:100%;max-height:62vh;object-fit:contain;align-self:center}}
#bar{{position:fixed;top:0;inset-inline-start:0;height:6px;background:var(--ac);width:0;transition:width .25s}}
#nav{{position:fixed;bottom:2vh;left:0;right:0;display:flex;justify-content:center;align-items:center;gap:12px;direction:ltr}}
#nav button{{background:var(--ac);color:#fff;border:0;border-radius:999px;font-size:clamp(18px,2.6vw,30px);padding:.5em 1.1em;cursor:pointer}}
#nav button.g{{background:transparent;color:var(--mu);border:2px solid var(--mu)}}
#c{{color:var(--mu);font-size:clamp(14px,2vw,22px);min-width:4.5em;text-align:center}}
</style></head><body><div id="bar"></div>
{body}
<div id="nav"><button id="p" aria-label="prev">&#9664;</button><span id="c"></span><button id="n" aria-label="next">&#9654;</button>
<button class="g" id="th" title="theme">&#9680;</button><button class="g" id="fs" title="fullscreen">&#9974;</button></div>
<script>
var S=[].slice.call(document.querySelectorAll('.s')),i=0,R={'true' if rtl else 'false'};
function show(k){{i=Math.max(0,Math.min(S.length-1,k));S.forEach(function(x,j){{x.classList.toggle('on',j===i)}});
document.getElementById('c').textContent=(i+1)+' / '+S.length;document.getElementById('bar').style.width=((i+1)/S.length*100)+'%'}}
function nx(){{show(i+1)}}function pv(){{show(i-1)}}
document.getElementById('n').onclick=R?pv:nx;document.getElementById('p').onclick=R?nx:pv;
document.getElementById('th').onclick=function(){{document.body.classList.toggle('dark')}};
function fs(){{var e=document.documentElement;try{{document.fullscreenElement?document.exitFullscreen():e.requestFullscreen()}}catch(x){{}}}}
document.getElementById('fs').onclick=fs;
document.addEventListener('keydown',function(ev){{var k=ev.key;
if(k==='ArrowRight')R?pv():nx();else if(k==='ArrowLeft')R?nx():pv();
else if(k===' '||k==='Enter'||k==='PageDown')nx();else if(k==='PageUp'||k==='Backspace')pv();
else if(k==='Home')show(0);else if(k==='End')show(S.length-1);else if(k==='f'||k==='F')fs();else if(k==='t'||k==='T')document.body.classList.toggle('dark')}});
var sx=null;document.addEventListener('touchstart',function(e){{sx=e.touches[0].clientX}});
document.addEventListener('touchend',function(e){{if(sx===null)return;var d=e.changedTouches[0].clientX-sx;
if(Math.abs(d)>50){{(d<0)===R?pv():nx()}}sx=null}});
show(0);
</script></body></html>"""


def image_model_name():
    return _setting("OPENAI_IMAGE_MODEL", DEFAULT_IMAGE_MODEL).strip() or DEFAULT_IMAGE_MODEL


def image_quality():
    quality = _setting("OPENAI_IMAGE_QUALITY", DEFAULT_IMAGE_QUALITY).strip().lower()
    return quality if quality in {"low", "medium", "high"} else DEFAULT_IMAGE_QUALITY


def image_size():
    size = _setting("OPENAI_IMAGE_SIZE", DEFAULT_IMAGE_SIZE).strip().lower()
    return size if size in {"1024x1024", "1536x1024", "1024x1536"} else DEFAULT_IMAGE_SIZE


def approved_drawing_png(data):
    draw = (data or {}).get("drawing") if isinstance(data, dict) else None
    if not isinstance(draw, dict) or not draw.get("approved"):
        return None
    raw = draw.get("composed") or ""
    if not raw:
        return None
    try:
        return base64.b64decode(raw)
    except Exception:
        return None


def _drawing_font(size):
    from PIL import ImageFont

    candidates = [
        r"C:\Windows\Fonts\tahoma.ttf",
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\segoeui.ttf",
        "/usr/share/fonts/truetype/noto/NotoNaskhArabic-Regular.ttf",
        "/usr/share/fonts/truetype/noto/NotoSansArabic-Regular.ttf",
        "/usr/share/fonts/truetype/noto/NotoKufiArabic-Regular.ttf",
        "/usr/share/fonts/opentype/noto/NotoNaskhArabic-Regular.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                continue
    return ImageFont.load_default()


def _drawing_label(text, lang):
    text = western_digits(text).strip()
    if not text:
        return ""
    if lang == "العربية" or any("\u0600" <= ch <= "\u06FF" for ch in text):
        try:
            import arabic_reshaper
            from bidi.algorithm import get_display
            return get_display(arabic_reshaper.reshape(text))
        except Exception:
            return text
    return text


def compose_drawing(image_bytes, title, labels, lang):
    """يضع العناوين فوق الرسم بخط حقيقي، بلا الاعتماد على حروف داخل الصورة."""
    from PIL import Image, ImageDraw

    im = Image.open(io.BytesIO(image_bytes)).convert("RGB")
    width = 1200
    height = max(1, int(im.height * width / max(im.width, 1)))
    im = im.resize((width, height))
    clean_labels = [western_digits(x).strip() for x in (labels or []) if str(x).strip()][:6]
    title = western_digits(title or "").strip()
    line_h = 42
    pad = 28
    extra = pad * 2 + (line_h if title else 0) + line_h * len(clean_labels)
    canvas = Image.new("RGB", (width, height + extra), "#fffdf8")
    canvas.paste(im, (0, 0))
    draw = ImageDraw.Draw(canvas)
    draw.rectangle((0, height, width, height + extra), fill="#fffdf8")
    draw.line((0, height, width, height), fill="#c4a35a", width=3)
    y = height + pad
    rtl = lang == "العربية"
    if title:
        font = _drawing_font(30)
        shown = _drawing_label(title, lang)
        box = draw.textbbox((0, 0), shown, font=font)
        tw = box[2] - box[0]
        x = width - pad - tw if rtl else pad
        draw.text((x, y), shown, font=font, fill="#1a2744")
        y += line_h
    font = _drawing_font(26)
    for i, label in enumerate(clean_labels, 1):
        shown = _drawing_label(f"{i}. {label}", lang)
        box = draw.textbbox((0, 0), shown, font=font)
        tw = box[2] - box[0]
        x = width - pad - tw if rtl else pad
        draw.text((x, y), shown, font=font, fill="#1a2744")
        y += line_h
    out = io.BytesIO()
    canvas.save(out, "PNG")
    return out.getvalue()


def drawing_prompt(draft, lang):
    notes = []
    for block in (draft.get("lesson_blocks") or [])[:4]:
        notes.append(f"{block.get('heading', '')}: {(block.get('content') or '')[:220]}")
    subject = str(st.session_state.get("pf_subject") or prof("subject") or "").strip()
    grade = str(st.session_state.get("prep_grade") or prof("grade") or "").strip()
    return (
        "Create one clean educational classroom illustration for a Tunisian middle-school or secondary lesson.\n"
        f"Subject: {subject}\n"
        f"Grade: {grade}\n"
        f"Lesson title: {draft.get('title') or ''}\n"
        f"Axis: {draft.get('field') or ''}\n"
        f"Lesson language: {lang}\n"
        "Teacher request: a simple diagram that helps explain this lesson.\n"
        "Lesson notes:\n" + "\n".join(notes) + "\n"
        "Rules:\n"
        "- Do not write any letters, words, numbers, labels, captions, watermarks, or logos in the image.\n"
        "- Leave a calm empty margin. Real labels will be added later as text.\n"
        "- Do not copy a textbook page, a ministry book figure, or a copyrighted illustration.\n"
        "- No real identifiable children, no violence, and no exam answers.\n"
        "- Keep it simple, printable, high contrast, and suitable for a classroom board and an A4 paper.\n"
        "- One scene only."
    )


def generate_lesson_drawing(prompt):
    if not configured_key():
        raise RuntimeError("الرسم غير متاح الآن. جذاذتك وعرضك كما هما.")
    client = get_client()
    models = [image_model_name()]
    for name in IMAGE_MODEL_FALLBACKS:
        if name not in models:
            models.append(name)
    last_error = None
    for model in models:
        import time as _t
        _t0 = _t.time()
        try:
            result = client.images.generate(
                model=model,
                prompt=prompt,
                size=image_size(),
                quality=image_quality(),
            )
            raw = (result.data[0].b64_json or "") if result.data else ""
            if not raw:
                raise RuntimeError("empty image")
            log_event("image", model, True, (_t.time() - _t0) * 1000, 0)
            return base64.b64decode(raw)
        except Exception as e:
            last_error = e
            log_event("image", model, False, (_t.time() - _t0) * 1000, 0, e)
            log.warning("تعذر رسم الحصة بالنموذج %s", model)
            if model != models[-1] and _model_unavailable(e):
                continue
            if model != models[-1]:
                continue
    raise last_error or RuntimeError("تعذّر إكمال هذه الخطوة الآن. مكتبك محفوظ. أعد المحاولة بعد قليل.")


def _save_lesson_drawing(draw):
    d = st.session_state.get("draft_lesson") or {}
    d["drawing"] = draw
    st.session_state.draft_lesson = d
    save_draft(st.session_state["chat_id_lesson"], "lesson", d)


def _drawing_allowed():
    user = st.session_state.get("user") or {}
    if user.get("email"):
        tries = int(((st.session_state.get("draft_lesson") or {}).get("drawing") or {}).get("tries") or 0)
        if tries >= 3:
            st.warning("أعدت الرسم ثلاث مرات لهذه الجذاذة. اعتمد الرسم الحالي أو احذفه.")
            return False
        return True
    if int(st.session_state.get("guest_draw_used", 0)) >= 1:
        st.warning("جرّبت الرسم. ادخل ببريدك لتتابع.")
        return False
    return True


def _build_lesson_drawing(lang, previous=None):
    d = st.session_state.get("draft_lesson") or {}
    labels_text = (previous or {}).get("labels_text")
    if labels_text is None:
        labels_text = western_digits(d.get("title") or "")
    raw = generate_lesson_drawing(drawing_prompt(d, lang))
    labels = [x.strip() for x in str(labels_text).splitlines() if x.strip()]
    composed = compose_drawing(raw, d.get("title") or "", labels, lang)
    tries = int((previous or {}).get("tries") or 0) + 1
    _save_lesson_drawing({
        "labels_text": labels_text,
        "image": base64.b64encode(raw).decode("ascii"),
        "composed": base64.b64encode(composed).decode("ascii"),
        "approved": False,
        "tries": tries,
    })
    if not (st.session_state.get("user") or {}).get("email"):
        st.session_state.guest_draw_used = int(st.session_state.get("guest_draw_used", 0)) + 1


def lesson_drawing_ui(lang):
    d = st.session_state.get("draft_lesson")
    if not d:
        return
    if not configured_key():
        st.caption("إن احتجت رسماً لهذه الحصة: الرسم غير متاح الآن. جذاذتك وعرضك كما هما.")
        return
    draw = d.get("drawing") if isinstance(d.get("drawing"), dict) else {}
    label_key = f"draw_labels_{st.session_state.get('chat_id_lesson', 'lesson')}"
    if not draw.get("composed"):
        st.caption("إن احتجت رسماً لهذه الحصة.")
        if st.button("ابنِ رسماً", key="draw_build", use_container_width=True):
            if _drawing_allowed():
                with st.spinner("أجهّز الرسم..."):
                    try:
                        _build_lesson_drawing(lang)
                        st.rerun()
                    except Exception as e:
                        log.exception("lesson drawing")
                        st.error(friendly_error(e) if "الرسم غير متاح" not in str(e) else str(e))
        return
    try:
        st.image(base64.b64decode(draw["composed"]), use_container_width=True)
    except Exception:
        st.caption("تعذّر عرض الرسم الآن. جذاذتك محفوظة.")
        return
    if draw.get("approved"):
        st.success("اعتمدت الرسم. يدخل الورقة والعرض.")
    else:
        st.caption("راجع الرسم والعناوين. لا يدخل الورقة ولا العرض قبل الاعتماد.")
    if label_key not in st.session_state:
        st.session_state[label_key] = draw.get("labels_text") or western_digits(d.get("title") or "")
    labels_text = st.text_area("عناوين على الرسم، عنوان في كل سطر", key=label_key, height=90)
    if st.button("حدّث العناوين", key="draw_relabel", use_container_width=True):
        try:
            raw = base64.b64decode(draw.get("image") or "")
            labels = [x.strip() for x in labels_text.splitlines() if x.strip()]
            composed = compose_drawing(raw, d.get("title") or "", labels, lang)
            draw["labels_text"] = labels_text
            draw["composed"] = base64.b64encode(composed).decode("ascii")
            draw["approved"] = False
            _save_lesson_drawing(draw)
            st.rerun()
        except Exception:
            log.exception("relabel drawing")
            st.error("تعذّر تحديث العناوين الآن. الرسم السابق محفوظ.")
    if not draw.get("approved") and st.button("اعتمد هذا الرسم", type="primary", key="draw_ok", use_container_width=True):
        draw["approved"] = True
        _save_lesson_drawing(draw)
        st.rerun()
    if st.button("أعد الرسم", key="draw_again", use_container_width=True):
        if _drawing_allowed():
            with st.spinner("أجهّز الرسم..."):
                try:
                    previous = dict(draw)
                    previous["labels_text"] = labels_text
                    _build_lesson_drawing(lang, previous)
                    st.session_state.pop(label_key, None)
                    st.rerun()
                except Exception as e:
                    log.exception("redraw lesson")
                    st.error(friendly_error(e) if "الرسم غير متاح" not in str(e) else str(e))
    if st.button("احذف الرسم", key="draw_del", use_container_width=True):
        d = st.session_state.get("draft_lesson") or {}
        d.pop("drawing", None)
        st.session_state.draft_lesson = d
        save_draft(st.session_state["chat_id_lesson"], "lesson", d)
        st.session_state.pop(label_key, None)
        st.rerun()


def preview_lesson(lang, attach, part="all"):
    d = st.session_state.get("draft_lesson")
    if not d:
        st.markdown(
            """<div class="empty-desk">
            <strong>الورقة تظهر هنا</strong>
            <p>اختر الدرس من الأعلى ثم اضغط ابنِ المسودة. بعدها تعدّل وتحمّل.</p>
            </div>""",
            unsafe_allow_html=True,
        )
        return
    ver = st.session_state.get("ver_lesson", 0)
    if part in ("all", "draft"):
        st.markdown(f"### {western_digits(d['title'])}")
        st.caption(f"{LABELS[lang]['field']}: {western_digits(d['field'])}")
        for b in d["lesson_blocks"]:
            with st.expander(western_digits(b["heading"]), expanded=True):
                st.markdown(western_digits(b["content"]))
        with st.expander("عدّل المسودة قبل التحميل", expanded=False):
            new_title = st.text_input("عنوان الدرس", value=d.get("title", ""), key=f"ed_lesson_title_{ver}")
            new_field = st.text_input("المحور", value=d.get("field", ""), key=f"ed_lesson_field_{ver}")
            new_blocks = []
            for i, b in enumerate(d.get("lesson_blocks", [])):
                h = st.text_input(f"عنوان الجزء {i + 1}", value=b.get("heading", ""), key=f"ed_lesson_h_{ver}_{i}")
                c = st.text_area(f"محتوى الجزء {i + 1}", value=b.get("content", ""), key=f"ed_lesson_c_{ver}_{i}", height=120)
                new_blocks.append({"heading": h, "content": c})
            if st.button("احفظ التعديل", key=f"ed_lesson_save_{ver}", type="primary"):
                d["title"] = western_digits(new_title.strip() or d.get("title", ""))
                d["field"] = western_digits(new_field.strip())
                d["lesson_blocks"] = [{"heading": western_digits(x["heading"]), "content": western_digits(x["content"])} for x in new_blocks]
                st.session_state.draft_lesson = d
                save_draft(st.session_state["chat_id_lesson"], "lesson", d)
                st.session_state.ver_lesson = ver + 1
                st.rerun()
        if part == "draft":
            return
    _paper_dir = "rtl" if lang == "العربية" else "ltr"
    st.html(
        f"""<script>
        (function () {{
          const dir = "{_paper_dir}";
          const align = dir === "rtl" ? "right" : "left";
          const main = document.querySelector('[data-testid="stMain"]');
          if (!main) return;
          main.querySelectorAll("h3, [data-testid='stCaptionContainer'], [data-testid='stExpander']").forEach(function (el) {{
            const text = el.innerText || "";
            if (text.includes("قبل التحميل") || text.includes("الحصة التالية") || text.includes("عرض الدرس")) return;
            el.style.direction = dir;
            el.style.textAlign = align;
          }});
        }})();
        </script>""",
        unsafe_allow_javascript=True,
    )
    set_accent(accent_for("lesson"))
    if identity_before_download("lesson"):
        data = create_lesson_doc(d, lang, doc_meta(), chat_images("lesson") if attach else None).getvalue()
        show_first_guide("عدّل ما لا يناسب قسمك، ثم حمّل الورقة. Word للتعديل، وPDF للطباعة.")
        if not first_guide_on():
            st.caption("اختر الصيغة: Word للتعديل الحر، وPDF للطباعة كما راجعت الورقة.")
        download_pair(data, f"Jadhatha_{safe_name(prof('subject'))}_{safe_name(grade_label())}", "lesson",
                      "⬇️ جذاذة Word", "📕 جذاذة PDF", primary=True)

    # ---- عرض الدرس على الشاشة ----
    import hashlib
    st.markdown(
        """<div class="paper-card">
        <div class="paper-kicker">عرض الدرس</div>
        <h3>الجذاذة ورقتك.</h3>
        <p>عدّله قبل العرض. القرار يبقى لك.</p>
        </div>""",
        unsafe_allow_html=True,
    )
    st.caption("الشرائح تُبنى بضغطة واحدة، ثم تبقى هنا. بناؤها يُحسب من حد الجذاذات.")
    show_first_guide("إن أردت، اعرض الدرس على الشاشة.")
    _h = hashlib.md5(json.dumps(d, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()
    if st.button("اعرض الدرس على الشاشة", key="show_slides", use_container_width=True):
        if require_quota("lesson"):
            with st.spinner("أجهّز شرائح العرض..."):
                try:
                    st.session_state["lesson_deck"] = (_h, make_deck(d, lang).model_dump())
                    consume_quota("lesson")
                except Exception as e:
                    log.exception("make_deck")
                    st.error(friendly_error(e))
    _sd = st.session_state.get("lesson_deck")
    if _sd and _sd[0] == _h:
        _deck = _sd[1]
        _v = int(st.session_state.get("deck_ver", 0))

        def _deck_op(op, i=None):
            sl = _deck["slides"]
            if op == "del" and len(sl) > 1:
                sl.pop(i)
            elif op == "up" and i > 0:
                sl[i - 1], sl[i] = sl[i], sl[i - 1]
            elif op == "down" and i < len(sl) - 1:
                sl[i + 1], sl[i] = sl[i], sl[i + 1]
            elif op == "add":
                sl.append({"heading": "شريحة جديدة", "bullets": [""]})
            st.session_state["deck_ver"] = _v + 1

        with st.expander("✏️ عدّل الشرائح قبل العرض"):
            _deck["title"] = st.text_input("عنوان العرض", _deck["title"], key=f"dk_t_{_v}")
            for i, sl in enumerate(_deck["slides"]):
                with st.container(border=True):
                    sl["heading"] = st.text_input(f"عنوان الشريحة {i + 1}", sl["heading"], key=f"dk_h_{_v}_{i}")
                    _txt = st.text_area("النقاط (نقطة في كل سطر)", "\n".join(sl["bullets"]), key=f"dk_b_{_v}_{i}", height=110)
                    sl["bullets"] = [x.strip() for x in _txt.split("\n") if x.strip()]
                    b1, b2, b3, _x = st.columns([1, 1, 1, 3])
                    b1.button("⬆️", key=f"dk_up_{_v}_{i}", on_click=_deck_op, args=("up", i))
                    b2.button("⬇️", key=f"dk_dn_{_v}_{i}", on_click=_deck_op, args=("down", i))
                    b3.button("🗑️", key=f"dk_del_{_v}_{i}", on_click=_deck_op, args=("del", i))
            st.button("➕ أضف شريحة", key=f"dk_add_{_v}", on_click=_deck_op, args=("add",))
            _ask = st.text_input("أو اطلب تعديلاً بالكلام", placeholder="مثال: اختصر الشرائح، أضف مثالاً، بسّط اللغة", key=f"dk_ask_{_v}")
            if st.button("طبّق التعديل", key=f"dk_apply_{_v}") and _ask.strip() and require_quota("lesson"):
                with st.spinner("أعدّل الشرائح..."):
                    try:
                        _nd = parse_structured(
                            [{"role": "system", "content": f"عدّل شرائح العرض حسب طلب الأستاذ فقط، وأبقِ البنية نفسها. اللغة: {lang}."},
                             {"role": "user", "content": json.dumps(_deck, ensure_ascii=False) + "\n\nالطلب: " + _ask}],
                            SlideDeck, 0.3, kind="text", effort="low")
                        st.session_state["lesson_deck"] = (_h, _nd.model_dump())
                        consume_quota("lesson")
                        st.session_state["deck_ver"] = _v + 1
                        st.rerun()
                    except Exception as e:
                        log.exception("deck edit")
                        st.error(friendly_error(e))
        _html = build_slides_html(_sd[1], lang, doc_meta(), accent_for("lesson"), approved_drawing_png(d))
        try:
            import streamlit.components.v1 as components
            components.html(_html, height=560, scrolling=False)
        except Exception:
            pass
        st.caption("الأسهم أو اللمس للتنقل، وزر ⛶ للملء الشاشة. أو حمّل الملف أدناه وافتحه في أي متصفح بلا إنترنت.")
        st.download_button("⬇️ تحميل العرض (يعمل بلا إنترنت)", _html.encode("utf-8"),
                           f"Ardh_{safe_name(prof('subject'))}_{safe_name(d['title'])}.html", "text/html", use_container_width=True)


def preview_exam(lang, meta, target, attach):
    d = st.session_state.get("draft_exam")
    if not d:
        st.markdown(
            """<div class="empty-desk">
            <strong>الورقتان تظهران هنا</strong>
            <p>اختر الدروس ثم اضغط ابنِ الفرض. بعدها تراجع ورقة التلميذ وورقة الإصلاح قبل الطباعة.</p>
            </div>""",
            unsafe_allow_html=True,
        )
        return
    L = LABELS[lang]
    chat_id = st.session_state["chat_id_exam"]
    ver = st.session_state.get("ver_exam", 0)

    tot = exam_total(d)
    if abs(tot - target) > 0.01:
        st.warning(f"⚠️ مجموع النقاط الحالي {tot:g} وليس {target:g}.")
        if st.button(f"⚖️ وزّع النقاط تلقائياً ليصبح المجموع {target:g}", key="rescale"):
            rescale_points(d, target)
            save_draft(chat_id, "exam", d)
            st.session_state.ver_exam = ver + 1
            st.session_state.pop("exam_b", None)
            st.rerun()
    else:
        st.success(f"✅ المجموع {tot:g}")

    t_prev, t_key, t_edit, t_spec = st.tabs(["ورقة التلميذ", "ورقة الإصلاح", "عدّل الورقة", "جدول المواصفات"])
    with t_prev:
        st.markdown('<div class="paper-card"><div class="paper-kicker">ورقة التلميذ · بلا أجوبة</div><p>راجع الأسئلة والنقاط. الأجوبة ليست هنا.</p></div>', unsafe_allow_html=True)
        st.caption(f"{meta.get('school', '')} · {meta.get('teacher', '')} · {meta.get('subject', '')} · {meta.get('grade', '')}")
        if d.get("title"):
            st.markdown(f"### {western_digits(d['title'])}")
        n = 0
        for part in d["parts"]:
            ptot = round(sum(q["points"] for q in part["questions"]), 2)
            st.markdown(f"#### {western_digits(part['title'])} — {ptot:g} {L['pts']}")
            for q in part["questions"]:
                n += 1
                st.markdown(f"**{n}.** {western_digits(q['text'])}  \n`{q['points']:g} {L['pts']}` · {q['level']}")
                png = chart_png(q.get("chart"), lang)
                if png:
                    st.image(png, width=380)
    with t_edit:
        st.caption("عدّل السؤال أو نقاطه أو سلّم إصلاحه. الورقتان تتغيران معاً، والمجموع يبقى ظاهراً.")
        rows = [{"الجزء": pt, "السؤال": q["text"], "النقاط": float(q["points"]), "المستوى": q["level"],
                 "سلّم الإصلاح": q.get("answer") or ""} for pt, q in all_questions(d)]
        edited = st.data_editor(
            pd.DataFrame(rows), key=f"ed_exam_{ver}", hide_index=True, use_container_width=True, disabled=["الجزء"],
            column_config={
                "السؤال": st.column_config.TextColumn(width="medium"),
                "النقاط": st.column_config.NumberColumn(min_value=0.0, step=0.25),
                "المستوى": st.column_config.SelectboxColumn(options=["معرفة", "تطبيق", "تحليل"]),
                "سلّم الإصلاح": st.column_config.TextColumn(width="large"),
            },
        )
        changed, i = False, 0
        for part in d["parts"]:
            for q in part["questions"]:
                row = edited.iloc[i]
                i += 1
                txt, pts, lvl = row["السؤال"], row["النقاط"], row["المستوى"]
                ans = row["سلّم الإصلاح"]
                if isinstance(txt, str) and txt.strip() and txt != q["text"]:
                    q["text"], changed = txt, True
                if pts is not None and not pd.isna(pts) and float(pts) != float(q["points"]):
                    q["points"], changed = float(pts), True
                if lvl in ("معرفة", "تطبيق", "تحليل") and lvl != q["level"]:
                    q["level"], changed = lvl, True
                if isinstance(ans, str) and ans != (q.get("answer") or ""):
                    q["answer"], changed = ans, True
        if changed:
            save_draft(chat_id, "exam", d)
            st.session_state.pop("exam_b", None)
            st.rerun()
    with t_key:
        st.markdown('<div class="paper-card teacher"><div class="paper-kicker">ورقة الإصلاح · للأستاذ فقط</div><p>كل سؤال بنقاطه، وكل عنصر في الإصلاح بنقاطه. لا تُعطى للتلاميذ.</p></div>', unsafe_allow_html=True)
        st.caption(f"{meta.get('school', '')} · {meta.get('teacher', '')} · {meta.get('subject', '')} · {meta.get('grade', '')}")
        st.caption("كل سؤال بنقاطه، وكل عنصر في الإصلاح بنقاطه. هذه الورقة لا تُعطى للتلاميذ.")
        n = 0
        for part in d["parts"]:
            ptot = round(sum(q["points"] for q in part["questions"]), 2)
            st.markdown(f"#### {western_digits(part['title'])} — {ptot:g} {L['pts']}")
            for q in part["questions"]:
                n += 1
                st.markdown(f"**{n}.** {western_digits(q['text'])}")
                st.caption(f"{q['points']:g} {L['pts']} · {q['level']}")
                st.info(western_digits(q.get("answer") or "لم يُكتب سلّم هذا السؤال بعد. اطلب في المحادثة: اكتب سلّم الإصلاح عنصراً بعنصر."))
    with t_spec:
        qs = all_questions(d)
        df = pd.DataFrame([{"السؤال": i, "الجزء": pt, "الهدف": q["objective"], "المستوى": q["level"], "النقاط": q["points"]}
                           for i, (pt, q) in enumerate(qs, 1)])
        st.dataframe(df, use_container_width=True, hide_index=True)
        st.bar_chart(df.groupby("المستوى")["النقاط"].sum())

    imgs = chat_images("exam") if attach else None
    base = f"{safe_name(prof('subject'))}_{safe_name(grade_label())}"
    set_accent(accent_for("exam"))
    if identity_before_download("exam"):
        meta = {**meta, **doc_meta()}
        st.caption("اختر الصيغة: Word للتعديل الحر، وPDF للطباعة كما راجعت الورقة.")
        download_pair(create_exam_doc(d, lang, meta, imgs).getvalue(), f"Examen_{base}", "exam_student",
                      "⬇️ ورقة التلميذ Word", "📕 ورقة التلميذ PDF", primary=True)
        download_pair(create_answer_key_doc(d, lang, meta).getvalue(), f"Corrige_{base}", "exam_key",
                      "⬇️ ورقة الإصلاح Word", "📕 ورقة الإصلاح PDF")

    with st.expander("نسخة ثانية للقسم", expanded=False):
        if st.button("ابنِ نسخة B", use_container_width=True):
            if require_quota("exam"):
                with st.spinner("جاري بناء النسخة B..."):
                    try:
                        b = parse_structured(
                            [{"role": "system", "content": f"أعد كتابة هذا الامتحان كنسخة B مكافئة في الصعوبة والأهداف والمستويات وعدد الأسئلة ومجموع النقاط ({target:g})، "
                                                          f"مع تغيير الأرقام والأمثلة والصياغة، وحافظ على نفس الأجزاء. اللغة: {lang}. "
                                                          f"لكل سؤال اكتب سلّم إصلاح بعناصر، أمام كل عنصر نقاطه، ومجموع العناصر يساوي نقاط السؤال بالضبط."},
                             {"role": "user", "content": json.dumps(d, ensure_ascii=False)}],
                            ExamModel, 0.6).model_dump()
                        if abs(exam_total(b) - target) > 0.01:
                            rescale_points(b, target)
                        st.session_state.exam_b = b
                        consume_quota("exam")
                    except Exception as e:
                        log.exception("version B")
                        st.error(friendly_error(e))
        b = st.session_state.get("exam_b")
        if b and identity_ready():
            meta = {**meta, **doc_meta()}
            download_pair(create_exam_doc(b, lang, meta, imgs, " (B)").getvalue(), f"Examen_B_{base}", "exam_student_b",
                          "⬇️ ورقة التلميذ B Word", "📕 ورقة التلميذ B PDF")
            download_pair(create_answer_key_doc(b, lang, meta).getvalue(), f"Corrige_B_{base}", "exam_key_b",
                          "⬇️ ورقة الإصلاح B Word", "📕 ورقة الإصلاح B PDF")


# =====================================================================
# الدخول
# =====================================================================
def login_pepper():
    conn = db()
    row = conn.execute("SELECT v FROM app_meta WHERE k=?", ("login_pepper",)).fetchone()
    if row and row[0]:
        conn.close()
        return row[0]
    pepper = secrets.token_hex(32)
    conn.execute("DELETE FROM app_meta WHERE k=?", ("login_pepper",))
    conn.execute("INSERT INTO app_meta (k, v) VALUES (?,?)", ("login_pepper", pepper))
    conn.commit()
    conn.close()
    return pepper


def code_hash(code):
    return hmac.new(login_pepper().encode(), code.encode(), hashlib.sha256).hexdigest()


def _first_setting(*names):
    for name in names:
        value = _setting(name, "").strip()
        if value:
            return value
    return ""


def mail_from():
    return _first_setting("MAIL_FROM", "SMTP_FROM", "SENDER_EMAIL", "BREVO_FROM", "FROM_EMAIL")


def brevo_key():
    return _first_setting("BREVO_API_KEY", "BREVO_KEY")


def mail_ready():
    sender = mail_from()
    if not sender:
        return False
    if brevo_key():
        return True
    return bool(_setting("SMTP_HOST", "").strip())


def _login_mail_text(code):
    return (
        "رمز الدخول إلى مكتبك البيداغوجي: " + code + "\n"
        "صالح لمدة 10 دقائق.\n"
        "إن لم تطلب هذا الرمز، تجاهل الرسالة.\n"
    )


def _login_mail_html(code):
    return (
        "<div dir='rtl' style='font-family:Tahoma,Arial,sans-serif;color:#1a2744;line-height:1.7'>"
        "<p>رمز الدخول إلى مكتبك البيداغوجي:</p>"
        "<p style='font-size:28px;letter-spacing:4px;font-weight:700'>" + code + "</p>"
        "<p>صالح لمدة 10 دقائق.</p>"
        "<p>إن لم تطلب هذا الرمز، تجاهل الرسالة.</p>"
        "</div>"
    )


def _send_login_mail_brevo(email, code, sender):
    payload = json.dumps({
        "sender": {"name": "مكتبي البيداغوجي", "email": sender},
        "to": [{"email": email}],
        "subject": "رمز الدخول إلى مكتبك البيداغوجي",
        "textContent": _login_mail_text(code),
        "htmlContent": _login_mail_html(code),
    }).encode("utf-8")
    req = urllib.request.Request(
        "https://api.brevo.com/v3/smtp/email",
        data=payload,
        headers={
            "accept": "application/json",
            "content-type": "application/json",
            "api-key": brevo_key(),
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            if resp.status >= 300:
                raise RuntimeError("mail api")
    except urllib.error.HTTPError as e:
        raise RuntimeError("mail api") from e


def _send_login_mail_smtp(email, code, sender):
    msg = EmailMessage()
    msg["Subject"] = "رمز الدخول إلى مكتبك البيداغوجي"
    msg["From"] = formataddr(("مكتبي البيداغوجي", sender))
    msg["To"] = email
    msg.set_content(_login_mail_text(code))
    msg.add_alternative(_login_mail_html(code), subtype="html")
    host = _setting("SMTP_HOST", "").strip()
    port = int(_setting("SMTP_PORT", "587") or "587")
    user = _setting("SMTP_USER", "").strip()
    password = _setting("SMTP_PASSWORD", "")
    use_tls = _setting("SMTP_TLS", "1").strip() != "0"
    if port == 465:
        smtp = smtplib.SMTP_SSL(host, port, timeout=20)
    else:
        smtp = smtplib.SMTP(host, port, timeout=20)
    with smtp:
        smtp.ehlo()
        if port != 465 and use_tls:
            smtp.starttls()
            smtp.ehlo()
        if user:
            smtp.login(user, password)
        smtp.send_message(msg)


def send_app_mail(to_email, subject, text, html_body):
    to_email = (to_email or "").strip()
    if not mail_ready() or not to_email:
        return False
    sender = mail_from()
    if brevo_key():
        payload = json.dumps({
            "sender": {"name": "مكتبي البيداغوجي", "email": sender},
            "to": [{"email": to_email}],
            "subject": subject,
            "textContent": text,
            "htmlContent": html_body,
        }).encode("utf-8")
        req = urllib.request.Request(
            "https://api.brevo.com/v3/smtp/email",
            data=payload,
            headers={
                "accept": "application/json",
                "content-type": "application/json",
                "api-key": brevo_key(),
            },
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=20) as resp:
                if resp.status >= 300:
                    raise RuntimeError("mail api")
        except urllib.error.HTTPError as e:
            raise RuntimeError("mail api") from e
        return True
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = formataddr(("مكتبي البيداغوجي", sender))
    msg["To"] = to_email
    msg.set_content(text)
    msg.add_alternative(html_body, subtype="html")
    host = _setting("SMTP_HOST", "").strip()
    port = int(_setting("SMTP_PORT", "587") or "587")
    user = _setting("SMTP_USER", "").strip()
    password = _setting("SMTP_PASSWORD", "")
    use_tls = _setting("SMTP_TLS", "1").strip() != "0"
    if port == 465:
        smtp = smtplib.SMTP_SSL(host, port, timeout=20)
    else:
        smtp = smtplib.SMTP(host, port, timeout=20)
    with smtp:
        smtp.ehlo()
        if port != 465 and use_tls:
            smtp.starttls()
            smtp.ehlo()
        if user:
            smtp.login(user, password)
        smtp.send_message(msg)
    return True


def send_login_mail(email, code):
    return send_app_mail(
        email,
        "رمز الدخول إلى مكتبك البيداغوجي",
        _login_mail_text(code),
        _login_mail_html(code),
    )


def voice_inbox():
    return _first_setting("ADMIN_EMAIL", "CONTACT_EMAIL").strip().lower()


def notify_voice_mail(email, kind, note, named, display_name):
    inbox = voice_inbox()
    if not inbox:
        return False
    label = VOICE_LABELS.get(kind, kind)
    who = (display_name or "").strip() if named else "بلا اسم"
    body_note = (note or "").strip() or "بلا جملة إضافية."
    text = (
        "وصل صوت أستاذ إلى مكتبك البيداغوجي.\n"
        f"النوع: {label}\n"
        f"الإرسال: {who}\n"
        f"بريد الأستاذ: {email}\n"
        f"الرسالة: {body_note}\n"
        "الرد يكون من لوحة المشرف داخل التطبيق.\n"
    )
    html_body = (
        "<div dir='rtl' style='font-family:Tahoma,Arial,sans-serif;color:#1a2744;line-height:1.7'>"
        "<p>وصل صوت أستاذ إلى مكتبك البيداغوجي.</p>"
        f"<p>النوع: {html.escape(label)}</p>"
        f"<p>الإرسال: {html.escape(who)}</p>"
        f"<p>بريد الأستاذ: {html.escape(email)}</p>"
        f"<p>الرسالة: {html.escape(body_note)}</p>"
        "<p>الرد يكون من لوحة المشرف داخل التطبيق.</p>"
        "</div>"
    )
    return send_app_mail(inbox, "صوت أستاذ: " + label, text, html_body)


def request_login_code(email):
    email = (email or "").strip().lower()
    if not EMAIL_RE.match(email):
        return "bad"
    conn = db()
    row = conn.execute("SELECT sent_at FROM login_codes WHERE email=?", (email,)).fetchone()
    conn.close()
    if row and row[0]:
        try:
            sent = datetime.fromisoformat(row[0])
        except ValueError:
            sent = None
        if sent and (datetime.now() - sent).total_seconds() < 60:
            return "wait"
    if not mail_ready():
        return "fail"
    code = f"{secrets.randbelow(1000000):06d}"
    try:
        send_login_mail(email, code)
    except Exception:
        log.exception("send_login_mail")
        return "fail"
    now = datetime.now()
    hashed = code_hash(code)
    conn = db()
    conn.execute("DELETE FROM login_codes WHERE email=?", (email,))
    conn.execute(
        "INSERT INTO login_codes (email, code_hash, expires, attempts, sent_at) VALUES (?,?,?,?,?)",
        (email, hashed, (now + timedelta(minutes=10)).isoformat(timespec="seconds"), 0,
         now.isoformat(timespec="seconds")),
    )
    conn.commit()
    conn.close()
    return "sent"


def confirm_login_code(email, code):
    email = (email or "").strip().lower()
    code = re.sub(r"\D", "", code or "")
    hashed = code_hash(code) if len(code) == 6 else ""
    conn = db()
    row = conn.execute(
        "SELECT code_hash, expires, attempts FROM login_codes WHERE email=?", (email,)
    ).fetchone()
    if not row:
        conn.close()
        return "expired"
    stored, expires, attempts = row
    try:
        dead = datetime.fromisoformat(expires) < datetime.now()
    except ValueError:
        dead = True
    if dead or int(attempts or 0) >= 5:
        conn.execute("DELETE FROM login_codes WHERE email=?", (email,))
        conn.commit()
        conn.close()
        return "expired"
    if len(code) != 6 or not hmac.compare_digest(stored, hashed):
        conn.execute("UPDATE login_codes SET attempts=? WHERE email=?", (int(attempts or 0) + 1, email))
        conn.commit()
        conn.close()
        return "wrong"
    conn.execute("DELETE FROM login_codes WHERE email=?", (email,))
    conn.commit()
    conn.close()
    return "ok"


def open_email_desk(email):
    name = get_or_create_account(email)
    st.session_state.clear()
    st.session_state.user = {"email": email, "owner": email, "display": name}
    st.session_state["_tok"] = session_create(st.session_state.user)
    st.query_params["s"] = st.session_state["_tok"]
    st.rerun()


def email_box(key):
    pending = (st.session_state.get("login_pending") or "").strip().lower()
    if not pending:
        email = st.text_input(
            "📧 بريدك الإلكتروني",
            key=f"email_{key}",
            placeholder="name@example.com",
        )
        if st.button("أرسل الرمز", key=f"go_{key}", use_container_width=True):
            try:
                status = request_login_code(email)
            except Exception:
                log.exception("request_login_code")
                status = "fail"
            if status == "sent":
                st.session_state.login_pending = email.strip().lower()
                st.rerun()
            elif status == "wait":
                st.warning("انتظر دقيقة قبل طلب رمز جديد.")
            elif status == "bad":
                st.error("اكتب بريداً إلكترونياً صحيحاً.")
            else:
                st.error("تعذر إرسال الرمز الآن. أعد المحاولة بعد قليل.")
        return
    st.caption(f"الرمز أُرسل إلى {pending}")
    st.caption("أرسلنا رمزاً من 6 أرقام إلى بريدك. صلاحيته 10 دقائق.")
    code = st.text_input("الرمز", key=f"code_{key}", placeholder="000000", max_chars=6)
    c1, c2 = st.columns(2)
    if c1.button("ادخل", type="primary", key=f"code_go_{key}", use_container_width=True):
        try:
            status = confirm_login_code(pending, code)
        except Exception:
            log.exception("confirm_login_code")
            status = "expired"
        if status == "ok":
            open_email_desk(pending)
        elif status == "wrong":
            st.error("الرمز غير صحيح.")
        else:
            st.session_state.login_pending = ""
            st.error("انتهت صلاحية الرمز. اطلب رمزاً جديداً.")
    if c2.button("بريد آخر", key=f"code_back_{key}", use_container_width=True):
        st.session_state.login_pending = ""
        st.session_state.pop(f"email_{key}", None)
        st.session_state.pop(f"code_{key}", None)
        st.rerun()
    if st.button("أرسل رمزاً جديداً", key=f"code_again_{key}", use_container_width=True):
        try:
            status = request_login_code(pending)
        except Exception:
            log.exception("request_login_code")
            status = "fail"
        if status == "sent":
            st.success("أرسلنا رمزاً جديداً.")
        elif status == "wait":
            st.warning("انتظر دقيقة قبل طلب رمز جديد.")
        else:
            st.error("تعذر إرسال الرمز الآن. أعد المحاولة بعد قليل.")


PRIVACY_TEXT = """
- جذاذاتك وفروضك وعلاماتك تبقى ما دام حسابك موجوداً.
- صور أوراق التلاميذ تُحفظ 14 يوماً ثم تُحذف. العلامات تبقى.
- أوراقك لا تُستخدم لتدريب عام.
- يُرسَل نص طلباتك وصور الوثائق التي ترفعها إلى خدمة ذكاء اصطناعي خارجية (OpenAI) لمعالجتها فقط.
- إن طلبت رسم الحصة، يُرسل وصف الرسم إلى خدمة الذكاء الاصطناعي نفسها (OpenAI) لإنشائه فقط. الرسم لا يدخل الورقة ولا العرض قبل أن تعتمده.
- نحفظ بريدك وملفك البيداغوجي ومحادثاتك لنوفّر لك الخدمة وتجدها لاحقاً.
- الدخول بالبريد يتم برمز قصير نرسله إلى بريدك. لا نطلب كلمة سر.
- عند الاشتراك نحفظ مدة الدفع ومرجع العملية. لا نحفظ رقم بطاقتك. الدفع يتم على صفحة Flouci أو بتحويل تكتبه أنت.
- صوت الأستاذ يُحفظ مع بريدك، ويصل إلى بريد المكتب لنقرأه ونرد عليك داخل مكتبك. إن اخترت بلا اسم، لا يظهر اسمك للأساتذة الآخرين. لا نعرض أصوات الأساتذة علناً.
- قائمة أسماء القسم تُحفظ في جلستك فقط ولا تُرسَل للذكاء الاصطناعي إلا إذا اخترت أن يقرأ الاسم من الورقة. اختر «حسب ترتيب الرفع» لإبقاء الأسماء عندك. لا تُدخل معطيات حساسة أخرى عن التلاميذ.
- مخرجات الذكاء الاصطناعي قد تحتوي أخطاء: راجع كل جذاذة وامتحان وعلامة قبل اعتمادها.
- يبقى دخولك محفوظاً على هذا الجهاز حتى تضغط «خروج». إغلاق الصفحة لا يغلق الحساب.
- يمكنك في أي وقت حذف كل بياناتك من القائمة الجانبية (زر «احذف بياناتي»).
- التطبيق في مرحلة تجريبية؛ قد تتغير الميزات والحدود.
"""
CONTACT_EMAIL = _setting("CONTACT_EMAIL", "")
ADMIN_EMAIL = _setting("ADMIN_EMAIL", "").strip().lower()
APP_ROOT = os.path.dirname(os.path.abspath(__file__))
LOGO_PATH = os.path.join(APP_ROOT, "logo.png")


def logo_data_uri():
    if not os.path.isfile(LOGO_PATH):
        return ""
    with open(LOGO_PATH, "rb") as fh:
        return "data:image/png;base64," + base64.b64encode(fh.read()).decode("ascii")


try:
    st.set_page_config(
        page_title="مكتبي البيداغوجي",
        page_icon=LOGO_PATH if os.path.isfile(LOGO_PATH) else "🎓",
        layout="wide",
        initial_sidebar_state="collapsed",
    )
    st.html(
        """<script>
        (function () {
          if (document.querySelector('link[rel="apple-touch-icon"]')) return;
          var link = document.createElement("link");
          link.rel = "apple-touch-icon";
          link.href = "/app/static/apple-touch-icon.png";
          document.head.appendChild(link);
        })();
        </script>""",
        unsafe_allow_javascript=True,
    )

    st.html(
        """<div data-desk-token="__TOK__" hidden></div>
        <script>
        (function () {
          if (window.__deskMemory) return;
          window.__deskMemory = true;
          var YEAR = 34560000;
          function readDesk() {
            try {
              var ls = localStorage.getItem("desk_session");
              if (ls) return ls;
            } catch (e) {}
            var m = document.cookie.match(/(?:^|; )desk_session=([^;]+)/);
            return m ? decodeURIComponent(m[1]) : "";
          }
          function writeDesk(tok) {
            if (!tok || !/^[a-f0-9]{32,64}$/.test(tok)) return;
            try { localStorage.setItem("desk_session", tok); } catch (e) {}
            var secure = location.protocol === "https:" ? "; Secure" : "";
            document.cookie = "desk_session=" + encodeURIComponent(tok) + "; Max-Age=" + YEAR + "; Path=/; SameSite=Lax" + secure;
          }
          function clearDesk() {
            try { localStorage.removeItem("desk_session"); } catch (e) {}
            document.cookie = "desk_session=; Max-Age=0; Path=/; SameSite=Lax";
          }
          function freshToken() {
            var node = document.querySelector("[data-desk-token]");
            return node ? (node.getAttribute("data-desk-token") || "") : "";
          }
          function syncDesk() {
            try {
              var url = new URL(window.location.href);
              if (url.searchParams.get("out") === "1") {
                clearDesk();
                url.searchParams.delete("out");
                window.history.replaceState({}, "", url.toString());
                return;
              }
              var tok = url.searchParams.get("s") || freshToken();
              if (tok) writeDesk(tok);
              if (!url.searchParams.get("s")) {
                var saved = readDesk();
                if (saved) {
                  url.searchParams.set("s", saved);
                  window.location.replace(url.toString());
                }
              }
            } catch (e) {}
          }
          syncDesk();
          setInterval(syncDesk, 500);
          document.addEventListener("click", function (ev) {
            const tab = ev.target && ev.target.closest && ev.target.closest('[role="tab"]');
            if (!tab) return;
            const label = (tab.innerText || "").replace(/\\s+/g, " ").trim();
            if (label) localStorage.setItem("desk_tab", label);
          }, true);
          let tries = 0;
          const restoreTab = setInterval(function () {
            tries += 1;
            const want = localStorage.getItem("desk_tab") || "";
            const tabs = Array.from(document.querySelectorAll('[role="tab"]'));
            const tab = tabs.find(function (t) { return (t.innerText || "").replace(/\\s+/g, " ").trim() === want; });
            if (tab && tab.getAttribute("aria-selected") !== "true") tab.click();
            if ((tab && tab.getAttribute("aria-selected") === "true") || tries > 25) clearInterval(restoreTab);
          }, 200);
        })();
        </script>""".replace("__TOK__", (st.session_state.get("_tok") or "")),
        unsafe_allow_javascript=True,
    )

    st.markdown("""<style>
    :root { --ink:#1a2744; --paper:#f4efe6; --red:#8E1B2C; --red-d:#6d1220; --gold:#c4a35a; }
    .stApp { background: var(--paper); color: #1c1917; }
    [data-testid="stMain"], [data-testid="stMainBlockContainer"],
    section[data-testid="stSidebar"] { direction: rtl; }
    [data-testid="stHeader"], [data-testid="stToolbar"] { direction: ltr; }
    [data-testid="stTextInput"] input, [data-testid="stTextArea"] textarea { text-align: right; }
    [data-testid="InputInstructions"],
    [data-testid="stTextInput"] [data-testid="InputInstructions"],
    [data-testid="stTextArea"] [data-testid="InputInstructions"],
    [data-testid="stNumberInput"] [data-testid="InputInstructions"] {
      display: none !important; visibility: hidden !important; height: 0 !important; overflow: hidden !important; }
    [data-testid="stMain"], [data-testid="stMainBlockContainer"], [data-testid="stAppViewContainer"] {
      overflow-x: hidden !important; max-width: 100% !important; }
    [data-testid="stMarkdownContainer"], [data-testid="stMarkdownContainer"] p,
    [data-testid="stMarkdownContainer"] li, [data-testid="stMarkdownContainer"] h1,
    [data-testid="stMarkdownContainer"] h2, [data-testid="stMarkdownContainer"] h3,
    [data-testid="stMarkdownContainer"] h4, [data-testid="stExpander"] {
      max-width: 100% !important; overflow-wrap: anywhere; word-break: break-word; }
    [data-testid="stMarkdownContainer"] p, [data-testid="stMarkdownContainer"] li,
    [data-testid="stMarkdownContainer"] h1, [data-testid="stMarkdownContainer"] h2,
    [data-testid="stMarkdownContainer"] h3, [data-testid="stMarkdownContainer"] h4,
    [data-testid="stExpander"] summary, [data-testid="stExpander"] [data-testid="stMarkdownContainer"] {
      unicode-bidi: plaintext; text-align: start; }
    [data-testid="stMarkdownContainer"] table {
      display: block; max-width: 100%; overflow-x: auto; }
    [data-testid="stMarkdownContainer"] pre, [data-testid="stMarkdownContainer"] code {
      white-space: pre-wrap !important; overflow-wrap: anywhere; max-width: 100%; }
    iframe { max-width: 100% !important; }
    [data-testid="stImage"] img { max-width: 100% !important; height: auto !important; }
    [data-testid="stMultiSelect"] { max-width: 100% !important; }
    [data-testid="stMultiSelect"] [data-baseweb="select"] > div {
      min-height: 48px !important; height: auto !important; flex-wrap: wrap !important; }
    [data-testid="stMultiSelect"] [data-baseweb="tag"] {
      max-width: 100% !important; height: auto !important; white-space: normal !important;
      background: #fff !important; color: #1a2744 !important; border: 1px solid #eadfce !important; }
    [data-testid="stMultiSelect"] [data-baseweb="tag"] span,
    [data-testid="stMultiSelect"] [data-baseweb="tag"] div {
      white-space: normal !important; overflow: visible !important; text-overflow: unset !important;
      color: #1a2744 !important; max-width: 100% !important; }
    [data-baseweb="popover"] [role="option"],
    [data-baseweb="menu"] li, [role="listbox"] [role="option"],
    [data-baseweb="popover"] [role="option"] *,
    [role="listbox"] [role="option"] * {
      white-space: normal !important; height: auto !important; max-height: none !important;
      line-height: 1.45 !important; overflow: visible !important; text-overflow: unset !important;
      overflow-wrap: anywhere; }
    .picked-lessons {
      background: #fff; border: 1px solid #eadfce; border-radius: 14px; padding: 12px 14px; margin: 8px 0 12px; }
    .picked-lessons strong { display: block; color: #1a2744 !important; margin-bottom: 6px; }
    .picked-lessons p { margin: 0 0 6px; color: #1a2744 !important; line-height: 1.55; }
    .land-cards {
      display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px; margin: 0 0 18px; }
    .land-card {
      background: #fff; border: 1px solid #eadfce; border-radius: 16px; padding: 16px 16px 14px; }
    .land-card strong { display: block; color: #1a2744 !important; font-size: 18px; margin-bottom: 6px; }
    .land-card p { margin: 0; color: #5c5346 !important; font-size: 15px; line-height: 1.7; }
    .land-mail {
      background: #fff; border: 1px solid #eadfce; border-radius: 16px; padding: 14px 16px 6px; margin: 8px 0 12px; }
    .hero-card { border-bottom: 3px solid #c4a35a; }
    .hero-brand { display: flex; align-items: center; gap: 14px; }
    .hero-brand img {
      width: 64px; height: 64px; border-radius: 16px; background: #f4efe6;
      flex: 0 0 auto; object-fit: cover; }
    .hero-brand .hero-copy { min-width: 0; }
    .desk-hero {
      background: #1a2744; color: #f6f1e8; border-radius: 20px; padding: 22px 24px 18px;
      margin: 4px 0 16px; border-bottom: 3px solid #c4a35a; }
    .desk-hero .kicker { color: #c4a35a !important; font-weight: 700; font-size: 13px; }
    .desk-hero h2 { color: #ffffff !important; margin: 6px 0 6px; font-size: 28px; }
    .desk-hero p { color: #f6f1e8 !important; margin: 0; font-size: 16px; line-height: 1.7; }
    .empty-desk {
      background: #fff; border: 1px dashed #d8cbb8; border-radius: 16px; padding: 28px 22px; text-align: center; }
    .empty-desk strong { display: block; color: #1a2744; font-size: 18px; margin-bottom: 6px; }
    .empty-desk p { color: #5c5346 !important; margin: 0; }
    .paper-card {
      background: #fff; border: 1px solid #eadfce; border-radius: 16px; padding: 16px 16px 8px; margin: 8px 0 12px; }
    .paper-card.teacher {
      background: #fffaf3; border-right: 4px solid #8E1B2C; }
    .paper-card .paper-kicker { color: #8E1B2C !important; font-weight: 700; font-size: 13px; }
    .paper-card h3 { color: #1a2744 !important; margin: 4px 0 8px; }
    .paper-card p { color: #5c5346 !important; margin: 0 0 8px; }
    .first-guide {
      background: #fff; color: #1a2744 !important; border: 1px solid #eadfce;
      border-right: 4px solid #c4a35a; border-radius: 14px; padding: 12px 16px;
      margin: 8px 0 12px; font-size: 16px; line-height: 1.7; direction: rtl; text-align: right; }
    .ready-strip {
      background: #fff; border: 1px solid #eadfce; border-right: 4px solid #8E1B2C;
      border-radius: 14px; padding: 12px 16px; margin: 8px 0 14px; }
    .ready-strip strong { color: #1a2744; }
    .ready-strip span { color: #5c5346; }
    [data-testid="stHeader"] { background: transparent; }
    h1, h2, h3 { color: var(--ink) !important; }
    .hero-card, .hero-card h1, .hero-card h2, .hero-card p, .hero-card span, .hero-card div,
    .hero-card [data-testid="stMarkdownContainer"] p, .hero-card [data-testid="stMarkdownContainer"] span,
    .hero-card h1 span { color: #f6f1e8 !important; }
    [data-testid="stCaption"] { color: #5c5346 !important; font-size: 16px !important; line-height: 1.7 !important; }
    .desk-note {
      background: #fff; border: 1px solid #eadfce; border-radius: 14px;
      padding: 12px 14px; margin: 0 0 10px; color: #1a2744 !important;
      font-size: 16px; line-height: 1.7; }
    .desk-note strong { color: #1a2744 !important; }
    [data-testid="stExpandSidebarButton"], [data-testid="collapsedControl"] {
      width: auto !important; background: var(--ink); color: #fff !important; border-radius: 999px; padding: 6px 14px; }
    button[kind="primary"], [data-testid="stBaseButton-primary"] {
      background: var(--red) !important; border: none !important; color: #fff !important;
      border-radius: 12px !important; font-weight: 700 !important;
      box-shadow: 0 8px 18px rgba(142, 27, 44, .22); }
    button[kind="primary"]:hover, [data-testid="stBaseButton-primary"]:hover {
      background: var(--red-d) !important; }
    .stButton > button {
      border-radius: 12px !important; border-color: #e4d9c8 !important; font-weight: 600; }
    [data-testid="stFileUploaderDropzone"] {
      background: #fff !important; border: 2px dashed var(--red) !important; border-radius: 16px !important; }
    [data-testid="stFileUploaderDropzone"] button {
      background: var(--ink) !important; color: #fff !important; border: none !important; border-radius: 10px !important; }
    [data-testid="stCameraInput"] {
      background: #fff; border: 2px solid var(--red); border-radius: 16px; padding: 8px; }
    [data-testid="stCameraInput"] video, [data-testid="stCameraInput"] img {
      width: 100% !important; max-height: 72vh !important; object-fit: contain !important; border-radius: 12px; }
    .cam-desk {
      background: #fff; border: 1px solid #eadfce; border-radius: 20px; padding: 16px; margin: 8px 0 14px; }
    .cam-desk h3 { margin: 0 0 6px; color: #1a2744 !important; font-size: 22px; }
    .cam-desk p { margin: 0; color: #5c5346 !important; line-height: 1.7; }
    .grade-scope {
      background: #fff; border: 1px solid #eadfce; border-radius: 14px;
      padding: 10px 14px; margin: 4px 0 10px; color: #1a2744 !important; font-weight: 700; }
    .grade-steps { display: flex; gap: 8px; margin: 4px 0 16px; }
    .grade-step {
      flex: 1; background: #fff; border: 1px solid #eadfce; border-radius: 14px;
      padding: 10px 8px; text-align: center; color: #5c5346 !important; font-weight: 700; line-height: 1.45; }
    .grade-step b { display: block; font-size: 13px; color: inherit !important; }
    .grade-step span { display: block; font-size: 15px; color: inherit !important; }
    .grade-step.now { border-color: #8E1B2C; color: #8E1B2C !important; background: #fff7f6; }
    .grade-step.done { border-color: #1a2744; color: #1a2744 !important; background: #f7f4ee; }
    .grade-step-nav-mark { display: none; }
    .grade-first {
      background: #fffaf3; border: 1px solid #eadfce; border-radius: 16px;
      padding: 14px 16px; margin: 8px 0 12px; line-height: 1.85; color: #1c1917 !important; }
    .grade-first p { margin: 0 0 8px; color: #1c1917 !important; }
    .grade-first p:last-child { margin: 0; }
    .grade-review {
      background: #fff; border: 1px solid #eadfce; border-radius: 16px;
      padding: 12px 14px; margin: 8px 0 12px; }
    .grade-review h3 { margin: 0 0 6px; color: #1a2744 !important; }
    .grade-review p { margin: 0; color: #5c5346 !important; line-height: 1.7; }
    .grade-total {
      font-size: 28px; font-weight: 800; color: #1a2744 !important; margin: 4px 0 8px; }
    .grade-unsure {
      background: #fff7f6; border: 1px solid #8E1B2C; border-radius: 12px;
      padding: 8px 10px; margin: 0 0 8px; color: #8E1B2C !important; font-weight: 700; }
    .paper-cam {
      background: #111827; color: #fff; border-radius: 20px; padding: 12px; margin: 10px 0 8px;
      box-shadow: 0 16px 40px rgba(17, 24, 39, .28); }
    .paper-cam-stage {
      position: relative; width: 100%; min-height: min(68vh, 620px); background: #000;
      border-radius: 16px; overflow: hidden; }
    .paper-cam-stage video, .paper-cam-stage img {
      position: relative; z-index: 1; width: 100%; height: min(68vh, 620px);
      object-fit: contain; background: #111; display: block; }
    .paper-cam-stage video {
      transform: translateZ(0); -webkit-transform: translateZ(0);
      background: #000; }
    .paper-cam-stage video[hidden], .paper-cam-stage img[hidden] { display: none !important; }
    .paper-cam-native {
      display: flex; align-items: center; justify-content: center; position: relative;
      width: 100%; min-height: 56px; margin-top: 8px; border-radius: 14px;
      background: #fff; color: #1a2744 !important; font-weight: 800; font-size: 18px; }
    .paper-cam-native[hidden], .paper-cam-retry[hidden] { display: none !important; }
    .paper-cam-native input { position: absolute; inset: 0; width: 100%; height: 100%; opacity: 0; }
    .paper-cam-retry {
      width: 100%; min-height: 48px; margin-top: 8px; border: 0; border-radius: 12px;
      background: #334155; color: #fff !important; font-weight: 800; }
    .paper-cam-frame {
      pointer-events: none; z-index: 2; position: absolute; inset: 8% 7%; border: 2px solid rgba(255,255,255,.85);
      border-radius: 10px; }
    .paper-cam-hint {
      z-index: 3; position: absolute; left: 0; right: 0; top: 12px; text-align: center; color: #fff;
      font-weight: 700; text-shadow: 0 1px 8px #000; }
    .paper-cam-bar {
      display: grid !important; grid-template-columns: repeat(2, minmax(0, 1fr)) !important;
      gap: 8px; padding: 14px 6px 6px; align-items: center; }
    .paper-cam-bar-live { grid-template-columns: 1fr !important; }
    .paper-cam-bar-live .paper-cam-shot-row { gap: 18px; }
    .paper-cam-bar-live .paper-cam-side { max-width: 160px; }
    .paper-cam-shot-row {
      grid-column: 1 / -1; display: flex; justify-content: center; align-items: center; padding-top: 4px; }
    .paper-cam-shutter {
      width: 78px !important; height: 78px !important; min-width: 78px !important; max-width: 78px !important;
      min-height: 78px !important; max-height: 78px !important; padding: 0 !important;
      border-radius: 50% !important; aspect-ratio: 1 / 1 !important; box-sizing: border-box !important;
      border: 5px solid #fff !important; background: #8E1B2C !important; color: #fff !important;
      box-shadow: 0 0 0 4px rgba(255,255,255,.25); cursor: pointer; flex: 0 0 78px !important;
      display: inline-flex !important; align-items: center; justify-content: center; }
    .paper-cam-side {
      min-width: 0; width: 100%; border: 0 !important; border-radius: 12px !important; padding: 12px 6px; font-weight: 700;
      background: #1f2937 !important; color: #fff !important; cursor: pointer; font-size: 14px; }
    .paper-cam-status { text-align: center; color: #f6f1e8 !important; margin: 8px 0 0; font-size: 14px; }
    .paper-cam-preview-actions { display: flex; gap: 10px; justify-content: center; padding: 12px 4px 4px; }
    .paper-cam-preview-actions button {
      flex: 1; border: 0 !important; border-radius: 12px !important; padding: 14px 10px; font-weight: 800; cursor: pointer; }
    .paper-cam-keep { background: #8E1B2C !important; color: #fff !important; }
    .paper-cam-retake { background: #fff !important; color: #1a2744 !important; }
    .paper-cam-hint { color: #fff !important; }
    .paper-cam button, .paper-cam button span, .paper-cam button p,
    .paper-cam-side, .paper-cam-side span, .paper-cam-keep, .paper-cam-keep span {
      color: #ffffff !important; -webkit-text-fill-color: #ffffff !important; }
    .paper-cam-retake, .paper-cam-retake span, .paper-cam-retake p {
      color: #1a2744 !important; -webkit-text-fill-color: #1a2744 !important; }
    .phone-shot { margin: 8px 0 12px; }
    .phone-shot-main, .phone-shot-front {
      display: flex; align-items: center; justify-content: center;
      width: 100%; min-height: 64px; border-radius: 16px; font-weight: 800; font-size: 20px;
      cursor: pointer; border: 0; }
    .phone-shot-main { position: relative; background: #8E1B2C; color: #fff !important; box-shadow: 0 8px 18px rgba(142, 27, 44, .22); }
    .phone-shot-main input { position: absolute; inset: 0; width: 100%; height: 100%; opacity: 0; cursor: pointer; }
    .phone-shot-front {
      margin-top: 8px; min-height: 52px; background: #fff; color: #1a2744 !important;
      border: 1px solid #e4d9c8; font-size: 16px; }
    .phone-shot-status { text-align: center; color: #5c5346 !important; margin: 8px 0 0; font-size: 14px; }
    .gallery-pick {
      display: grid; grid-template-columns: 1fr 1fr; gap: 10px; margin: 8px 0 12px; }
    .gallery-pick-btn {
      position: relative; display: flex; flex-direction: column; align-items: center; justify-content: center;
      min-height: 84px; border: 1px solid #e4d9c8; border-radius: 16px; background: #fff; cursor: pointer; }
    .gallery-pick-btn b { color: #1a2744 !important; font-size: 18px; pointer-events: none; }
    .gallery-pick-btn span { color: #5c5346 !important; font-size: 13px; pointer-events: none; }
    .gallery-pick-btn input { position: absolute; inset: 0; width: 100%; height: 100%; opacity: 0; cursor: pointer; }
    .paper-cam-native {
      display: flex; align-items: center; justify-content: center; position: relative;
      width: 100%; min-height: 64px; margin: 0 0 10px; border-radius: 14px;
      background: #8E1B2C; color: #fff !important; -webkit-text-fill-color: #fff !important;
      font-weight: 800; font-size: 20px; }
    .paper-cam-native input { position: absolute; inset: 0; width: 100%; height: 100%; opacity: 0; }
    .paper-cam .paper-cam-side { width: 100%; min-height: 52px; }
    .paper-cam-take {
      grid-column: 1 / -1; width: 100%; min-height: 56px; border: 0; border-radius: 14px;
      background: #8E1B2C; color: #fff !important; font-weight: 800; font-size: 18px; cursor: pointer; }
    .paper-cam[hidden], .phone-shot[hidden] { display: none !important; }
    .paper-cam .paper-cam-bar .paper-cam-shutter,
    .paper-cam button.paper-cam-shutter {
      width: 78px !important; max-width: 78px !important; min-width: 78px !important;
      height: 78px !important; max-height: 78px !important; min-height: 78px !important;
      flex: 0 0 78px !important; padding: 0 !important; aspect-ratio: 1 / 1 !important;
      margin: 0 auto !important; }
    .page-strip { display: flex; gap: 8px; overflow-x: auto; padding: 6px 0 2px; }
    .page-chip {
      background: #fffaf3; border: 1px solid #eadfce; border-radius: 12px; padding: 8px 10px;
      min-width: 88px; text-align: center; color: #1a2744; font-weight: 700; }
    [data-testid="stTabs"] [role="tablist"] {
      display: flex !important; flex-wrap: wrap !important; gap: 6px !important;
      overflow: visible !important; width: 100% !important; }
    [data-testid="stTabs"] button, [data-testid="stTabs"] [role="tab"] {
      color: var(--ink) !important; opacity: 1 !important; visibility: visible !important;
      white-space: normal !important; overflow: visible !important; text-overflow: unset !important;
      min-width: max-content !important; max-width: none !important; height: auto !important;
      padding: 8px 10px !important; font-size: 15px !important; font-weight: 700 !important; }
    [data-testid="stTabs"] button p, [data-testid="stTabs"] [role="tab"] p,
    [data-testid="stTabs"] button span, [data-testid="stTabs"] [role="tab"] span,
    [data-testid="stTabs"] button div, [data-testid="stTabs"] [role="tab"] div {
      color: var(--ink) !important; opacity: 1 !important; visibility: visible !important;
      white-space: normal !important; overflow: visible !important; text-overflow: unset !important; }
    [data-testid="stTabs"] button[aria-selected="true"],
    [data-testid="stTabs"] [role="tab"][aria-selected="true"] {
      color: var(--red) !important; border-bottom-color: var(--red) !important; font-weight: 800 !important; }
    [data-testid="stTabs"] button[aria-selected="true"] p,
    [data-testid="stTabs"] [role="tab"][aria-selected="true"] p,
    [data-testid="stTabs"] button[aria-selected="true"] span,
    [data-testid="stTabs"] [role="tab"][aria-selected="true"] span {
      color: var(--red) !important; }
    .stButton > button, .stButton > button p, .stButton > button span {
      color: var(--ink) !important; opacity: 1 !important; visibility: visible !important;
      white-space: normal !important; overflow: visible !important; }
    .stButton > button:disabled, .stButton > button:disabled p, .stButton > button:disabled span,
    .stButton > button[disabled], .stButton > button[disabled] p, .stButton > button[disabled] span {
      opacity: 0.45 !important; }
    button[kind="primary"], [data-testid="stBaseButton-primary"],
    button[kind="primary"] p, [data-testid="stBaseButton-primary"] p,
    button[kind="primary"] span, [data-testid="stBaseButton-primary"] span {
      color: #fff !important; }
    label, label p, [data-testid="stWidgetLabel"], [data-testid="stWidgetLabel"] p,
    [data-testid="stMarkdownContainer"] p, [data-testid="stMarkdownContainer"] span {
      color: #1c1917 !important; opacity: 1 !important; }
    @media (max-width: 768px) {
      [data-testid="stMainBlockContainer"] { padding-bottom: 88px !important; }
      [data-testid="stHorizontalBlock"] { flex-wrap: wrap !important; }
      [data-testid="stHorizontalBlock"] > div { min-width: 100% !important; flex: 1 1 100% !important; }
      [data-testid="stTabs"] button, [data-testid="stTabs"] [role="tab"] {
        flex: 1 1 46% !important; min-width: 46% !important; }
      .paper-cam-stage, .paper-cam-stage video, .paper-cam-stage img {
        min-height: 64vh; height: 64vh; }
      .paper-cam-side { min-width: 0; width: 100%; font-size: 13px; }
      .paper-cam .paper-cam-bar .paper-cam-shutter { margin: 0 auto; }
      .grade-step { padding: 8px 4px; }
      .grade-step span { font-size: 13px; }
      .stButton > button { min-height: 52px !important; }
      .phone-shot-main { min-height: 68px; font-size: 22px; }
      .land-cards { grid-template-columns: 1fr; }
      .hero-card h1 { font-size: 28px !important; }
      .hero-brand img { width: 56px; height: 56px; border-radius: 14px; }
    }
    [data-baseweb="input"] > div, [data-baseweb="textarea"] > div, [data-baseweb="select"] > div {
      background: #fff !important; border-radius: 10px !important; }
    section[data-testid="stSidebar"] {
      background: linear-gradient(180deg, #1a2744 0%, #12182b 100%); border-left: 3px solid var(--gold); }
    section[data-testid="stSidebar"] h1, section[data-testid="stSidebar"] h2, section[data-testid="stSidebar"] h3,
    section[data-testid="stSidebar"] label, section[data-testid="stSidebar"] p,
    section[data-testid="stSidebar"] .stCaption, section[data-testid="stSidebar"] span {
      color: #f6f1e8 !important; }
    section[data-testid="stSidebar"] [data-testid="stMetricValue"],
    section[data-testid="stSidebar"] [data-testid="stMetricLabel"] { color: var(--gold) !important; }
    section[data-testid="stSidebar"] [data-baseweb="select"] span,
    section[data-testid="stSidebar"] [data-baseweb="input"] input,
    section[data-testid="stSidebar"] textarea {
      color: #1c1917 !important;
    }
    [data-testid="stExpandSidebarButton"] svg, [data-testid="collapsedControl"] svg { fill: #fff !important; color: #fff !important; }
    [data-testid="stExpandSidebarButton"]::after, [data-testid="collapsedControl"]::after {
      content: " المادة والمستوى"; font-size: 14px; font-weight: 700; margin-inline-start: 6px; }
    div[data-testid="stVerticalBlockBorderWrapper"] {
      background: #fff; border-radius: 16px !important; border-color: #eadfce !important; }
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] label p,
    section[data-testid="stSidebar"] [data-testid="stWidgetLabel"],
    section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p,
    section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p,
    section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] span,
    section[data-testid="stSidebar"] .stButton > button,
    section[data-testid="stSidebar"] .stButton > button p,
    section[data-testid="stSidebar"] .stButton > button span {
      color: #f6f1e8 !important; }
    section[data-testid="stSidebar"] [data-baseweb="select"] span,
    section[data-testid="stSidebar"] [data-baseweb="input"] input,
    section[data-testid="stSidebar"] textarea {
      color: #1c1917 !important; }
    [data-testid="stMarkdownContainer"] .hero-card,
    [data-testid="stMarkdownContainer"] .hero-card p,
    [data-testid="stMarkdownContainer"] .hero-card span,
    [data-testid="stMarkdownContainer"] .hero-card div,
    [data-testid="stMarkdownContainer"] .hero-card h1 {
      color: #f6f1e8 !important; }
    [data-testid="stMarkdownContainer"] .hero-card .hero-kicker { color: #c4a35a !important; }
    [data-testid="stMain"] [data-testid="stMarkdownContainer"] .hero-card p { color: #f6f1e8 !important; }
    [data-testid="stMarkdownContainer"] .hero-brand img { background: #f4efe6 !important; }
    [data-testid="stMarkdownContainer"] .land-card strong,
    [data-testid="stMarkdownContainer"] .land-mail strong { color: #1a2744 !important; }
    [data-testid="stMarkdownContainer"] .land-card p { color: #5c5346 !important; }
    [data-testid="stMarkdownContainer"] .desk-hero,
    [data-testid="stMarkdownContainer"] .desk-hero p,
    [data-testid="stMarkdownContainer"] .desk-hero span,
    [data-testid="stMarkdownContainer"] .desk-hero div,
    [data-testid="stMarkdownContainer"] .desk-hero h2 {
      color: #f6f1e8 !important; }
    [data-testid="stMarkdownContainer"] .desk-hero .kicker { color: #c4a35a !important; }
    [data-testid="stMarkdownContainer"] .desk-hero h2 { color: #ffffff !important; }
    [data-testid="stMarkdownContainer"] .ready-strip strong { color: #1a2744 !important; }
    [data-testid="stMarkdownContainer"] .ready-strip span { color: #5c5346 !important; }
    [data-testid="stMarkdownContainer"] .empty-desk strong { color: #1a2744 !important; }
    [data-testid="stMarkdownContainer"] .empty-desk p { color: #5c5346 !important; }
    [data-testid="stMarkdownContainer"] .paper-card .paper-kicker { color: #8E1B2C !important; }
    [data-testid="stMarkdownContainer"] .paper-card h3 { color: #1a2744 !important; }
    [data-testid="stMarkdownContainer"] .first-guide { color: #1a2744 !important; }
    .stApp, [data-testid="stMarkdownContainer"] p { font-size: 16px; line-height: 1.7; }
    .stButton > button, [data-testid="stBaseButton-secondary"] { min-height: 48px !important; }
    button[kind="primary"], [data-testid="stBaseButton-primary"] { min-height: 56px !important; font-size: 18px !important; }
    [data-testid="stTextInput"] input, [data-testid="stSelectbox"] div[data-baseweb="select"] { min-height: 48px; }
    @media (max-width: 768px) {
      .stButton > button { width: 100%; }
    }
    html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {
      color-scheme: light !important; }
    .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"] {
      background: #f4efe6 !important; color: #1a2744 !important; }
    section[data-testid="stSidebar"],
    section[data-testid="stSidebar"] > div,
    [data-testid="stSidebarContent"] {
      background: #1a2744 !important; }
    [data-testid="stTextInput"] input,
    [data-testid="stTextArea"] textarea,
    [data-testid="stNumberInput"] input,
    [data-testid="stDateInput"] input,
    [data-baseweb="input"], [data-baseweb="input"] > div,
    [data-baseweb="base-input"],
    [data-baseweb="textarea"], [data-baseweb="textarea"] > div,
    [data-baseweb="select"] > div {
      background-color: #fff !important;
      color: #1a2744 !important;
      -webkit-text-fill-color: #1a2744 !important;
      caret-color: #1a2744 !important; }
    [data-testid="stTextInput"] input::placeholder,
    [data-testid="stTextArea"] textarea::placeholder,
    [data-baseweb="input"] input::placeholder,
    [data-baseweb="textarea"] textarea::placeholder {
      color: #5c5346 !important;
      -webkit-text-fill-color: #5c5346 !important;
      opacity: 1 !important; }
    [data-baseweb="select"] span, [data-baseweb="select"] div {
      color: #1a2744 !important; -webkit-text-fill-color: #1a2744 !important; }
    [data-baseweb="popover"], [data-baseweb="menu"], ul[role="listbox"], [role="option"] {
      background: #fff !important; color: #1a2744 !important; }
    [role="option"] span, [role="option"] div { color: #1a2744 !important; }
    [data-testid="stMain"] .stButton > button:not([kind="primary"]):not([data-testid="stBaseButton-primary"]),
    [data-testid="stMain"] .stButton > button:not([kind="primary"]):not([data-testid="stBaseButton-primary"]) p,
    [data-testid="stMain"] .stButton > button:not([kind="primary"]):not([data-testid="stBaseButton-primary"]) span {
      background: #fff !important; color: #1a2744 !important; }
    [data-testid="stMain"] label, [data-testid="stMain"] label p,
    [data-testid="stMain"] [data-testid="stWidgetLabel"] p,
    [data-testid="stMain"] [data-testid="stMarkdownContainer"] p {
      color: #1a2744 !important; }
    section[data-testid="stSidebar"] [data-baseweb="select"] span,
    section[data-testid="stSidebar"] [data-baseweb="select"] div,
    section[data-testid="stSidebar"] input,
    section[data-testid="stSidebar"] textarea {
      color: #1a2744 !important; -webkit-text-fill-color: #1a2744 !important; }
    section[data-testid="stSidebar"] .stButton > button,
    section[data-testid="stSidebar"] .stButton > button p,
    section[data-testid="stSidebar"] .stButton > button span {
      background: #fff !important;
      color: #1a2744 !important;
      -webkit-text-fill-color: #1a2744 !important; }
    </style>""", unsafe_allow_html=True)

    st.html(
        """<script>
        (function () {
          function phoneWidth() {
            const view = window.visualViewport && window.visualViewport.width;
            return Math.min(window.innerWidth || 9999, view || 9999);
          }
          function isPhone() { return phoneWidth() <= 768; }
          function sideOpen(side) {
            if (!side) return false;
            const box = side.getBoundingClientRect();
            if (side.getAttribute("aria-expanded") === "false") return false;
            if (side.getAttribute("data-collapsed") === "true") return false;
            return box.width > 40 && box.left > -20;
          }
          function closeMenu() {
            const side = document.querySelector('[data-testid="stSidebar"]');
            if (!sideOpen(side)) return true;
            const btn = document.querySelector('[data-testid="stSidebarCollapseButton"] button')
              || document.querySelector('button[aria-label="Collapse sidebar"]')
              || Array.from(side.querySelectorAll("button")).find(function (b) {
                return (b.innerText || "").indexOf("keyboard_double_arrow_left") !== -1;
              });
            if (btn) btn.click();
            return false;
          }
          document.addEventListener("click", function (ev) {
            if (!isPhone()) return;
            const t = ev.target;
            const openBtn = t && t.closest && (
              t.closest('[data-testid="stExpandSidebarButton"]')
              || t.closest('[data-testid="collapsedControl"]')
              || t.closest('[data-testid="stSidebarCollapsedControl"]')
            );
            if (openBtn) sessionStorage.setItem("desk_phone_menu", "1");
          }, true);
          setInterval(function () {
            if (!isPhone()) return;
            if (sessionStorage.getItem("desk_phone_menu") === "1") return;
            closeMenu();
          }, 400);
        })();
        </script>""",
        unsafe_allow_javascript=True,
    )

    if "user" not in st.session_state:
        _tok = st.query_params.get("s", "")
        _row = session_get(_tok) if _tok else None
        if _row:
            st.session_state.user = {"owner": _row[0], "email": _row[1] or None, "display": _row[2] or "الأستاذ(ة)"}
            st.session_state["_tok"] = _tok
            st.session_state["_restore"] = (_row[3], _row[4])
            st.rerun()

    if "user" not in st.session_state:
        _logo = logo_data_uri()
        _logo_html = (
            f'<img src="{_logo}" alt="مكتبي البيداغوجي" width="64" height="64" />'
            if _logo else ""
        )
        st.markdown(
            f"""<div class="hero-card" style="background:#1a2744;color:#f6f1e8;border-radius:20px;padding:28px 26px 22px;margin-bottom:18px">
            <div class="hero-brand">
            {_logo_html}
            <div class="hero-copy">
            <div class="hero-kicker" style="color:#c4a35a !important;font-weight:700;font-size:13px">من السابعة أساسي إلى البكالوريا · كل الاختصاصات</div>
            <h1 style="color:#ffffff !important;margin:8px 0 6px;font-size:34px">مكتبك البيداغوجي</h1>
            <p style="margin:0;font-size:18px;line-height:1.7;color:#f6f1e8 !important">حضّر حصتك. القرار يبقى لك.</p>
            </div>
            </div>
            </div>
            <div class="land-cards">
            <div class="land-card"><strong>الجذاذة</strong><p>المستوى والدرس من البرنامج. المسودة تخرج جاهزة، واسمك على الورقة.</p></div>
            <div class="land-card"><strong>عرض الدرس</strong><p>من الجذاذة يخرج عرض قصير للتلاميذ. تعدّله قبل أن تراه القسم.</p></div>
            <div class="land-card"><strong>الفرض وسلّمه</strong><p>الأجزاء والنقاط التي تحددها، ومعها عناصر الإجابة نقطة بنقطة.</p></div>
            <div class="land-card"><strong>تصحيح الأوراق</strong><p>تصوّر الورقة بكاميرا الهاتف، وتراجع العلامة قبل اعتمادها.</p></div>
            </div>""",
            unsafe_allow_html=True,
        )
        if st.button("ادخل إلى مكتبك", type="primary", use_container_width=True):
            st.session_state.user = {"email": None, "owner": "guest:" + str(uuid.uuid4()), "display": "الأستاذ(ة)"}
            st.session_state["_tok"] = session_create(st.session_state.user)
            st.query_params["s"] = st.session_state["_tok"]
            st.rerun()
        st.caption("بالدخول أنت توافق على سياسة الخصوصية، وتبقى مسؤولاً عن استعمال أسماء تلاميذك وفق ضوابط مؤسستك.")
        st.markdown('<div class="land-mail"><strong>بريدك يحفظ مكتبك. نرسل رمزاً قصيراً، بلا كلمة سر.</strong></div>', unsafe_allow_html=True)
        email_box("landing")
        with st.expander("🔒 سياسة الخصوصية والاستعمال"):
            st.markdown(PRIVACY_TEXT)
        st.stop()

    user = st.session_state.user
    handle_payment_return()
    init_profile_state()
    apply_pending_identity()
    if not isinstance(st.session_state.get("pf_exam_methods"), dict):
        st.session_state.pf_exam_methods = {}
    if not isinstance(st.session_state.get("pf_grading_methods"), dict):
        st.session_state.pf_grading_methods = {}
    if "pf_identity_ok" not in st.session_state:
        st.session_state.pf_identity_ok = bool(str(st.session_state.get("pf_name") or "").strip()
                                               and str(st.session_state.get("pf_school") or "").strip()
                                               and str(st.session_state.get("pf_school") or "").strip() != PROFILE_DEFAULTS["school"])
    if not st.session_state.get("_desk_restored"):
        st.session_state._desk_restored = True
        _desk = session_load_desk(st.session_state.get("_tok") or "")
        _photos_old = False
        if _desk.get("subject"):
            st.session_state.pf_subject = _desk["subject"]
            if _desk["subject"] in SUBJECT_CHOICES:
                st.session_state.subj_pick = _desk["subject"]
        if _desk.get("grade") in GRADES_SECONDARY:
            st.session_state.pf_grade = _desk["grade"]
        if isinstance(_desk.get("grades"), list) and _desk["grades"]:
            st.session_state.pf_grades = [g for g in _desk["grades"] if g in GRADES_SECONDARY] or st.session_state.pf_grades
        if _desk.get("section") in SECTIONS:
            st.session_state.pf_section = _desk["section"]
        if _desk.get("language") in ("العربية", "الفرنسية", "الإنجليزية"):
            st.session_state.pf_language = _desk["language"]
            if _desk.get("language_locked"):
                st.session_state.pf_language_locked = True
            elif _desk["language"] != suggested_language(st.session_state.get("pf_subject", ""), st.session_state.get("pf_grade")):
                st.session_state.pf_language = suggested_language(st.session_state.get("pf_subject", ""), st.session_state.get("pf_grade"))
                st.session_state.pf_language_locked = False
        if str(_desk.get("name") or "").strip():
            st.session_state.pf_name = str(_desk["name"]).strip()
        if str(_desk.get("school") or "").strip():
            st.session_state.pf_school = str(_desk["school"]).strip()
        if _desk.get("identity_ok"):
            st.session_state.pf_identity_ok = True
        if _desk.get("prep_grade") in GRADES_SECONDARY:
            st.session_state.prep_grade = _desk["prep_grade"]
        if _desk.get("prep_duration") in ("55 دقيقة", "ساعة", "ساعتان"):
            st.session_state.prep_duration = _desk["prep_duration"]
        if _desk.get("prep_section") in SECTIONS:
            st.session_state.prep_section = _desk["prep_section"]
        _sig = f"{st.session_state.get('pf_subject', '')}|{st.session_state.get('prep_grade') or st.session_state.get('pf_grade')}|{st.session_state.get('prep_section') or SECTION_NONE}"
        _saved_grade = _desk.get("prep_grade") or st.session_state.get("prep_grade") or st.session_state.get("pf_grade")
        _saved_axis = shown_title(_desk.get("axis") or "", _saved_grade)
        _saved_lesson = shown_title(_desk.get("lesson") or "", _saved_grade)
        if _saved_axis:
            st.session_state[f"prep_axis_pick|{_sig}"] = _saved_axis
        if _saved_axis and _saved_lesson:
            st.session_state[f"prep_lesson_pick|{_sig}|{_saved_axis}"] = _saved_lesson
        if isinstance(_desk.get("lesson_progress"), dict):
            st.session_state.lesson_progress = {
                str(k): v for k, v in _desk["lesson_progress"].items() if isinstance(v, dict)
            }
        if isinstance(_desk.get("lesson_built"), dict) and _desk["lesson_built"].get("lesson"):
            st.session_state._lesson_built = dict(_desk["lesson_built"])
        if isinstance(_desk.get("guest_draw_used"), int):
            st.session_state.guest_draw_used = max(0, int(_desk["guest_draw_used"]))
        if _desk.get("exam_grade") in GRADES_SECONDARY:
            st.session_state.exam_grade = _desk["exam_grade"]
        if _desk.get("exam_section") in SECTIONS:
            st.session_state.exam_section = _desk["exam_section"]
        if _desk.get("exam_type") in ("فرض مراقبة عدد 1", "فرض مراقبة عدد 2", "فرض تأليفي عدد 1", "فرض تأليفي عدد 2",
                                      "فرض تأليفي عدد 3", "فرض منزلي", "اختبار"):
            st.session_state.ex_type = _desk["exam_type"]
        if _desk.get("exam_duration") in ("ساعة واحدة", "ساعتان", "3 ساعات", "4 ساعات"):
            st.session_state.ex_duration = _desk["exam_duration"]
        if isinstance(_desk.get("exam_total"), (int, float)) and 1 <= float(_desk["exam_total"]) <= 100:
            st.session_state.ex_total = float(_desk["exam_total"])
        if isinstance(_desk.get("grading_methods"), dict):
            st.session_state.pf_grading_methods = dict(_desk["grading_methods"])
        if isinstance(_desk.get("lesson_methods"), dict):
            st.session_state.pf_lesson_methods = dict(_desk["lesson_methods"])
        if isinstance(_desk.get("exam_methods"), dict):
            st.session_state.pf_exam_methods = dict(_desk["exam_methods"])
        if _desk.get("grade_view") in (1, 2, 3):
            st.session_state.grade_view = int(_desk["grade_view"])
        if _desk.get("grade_unlocked") in (1, 2, 3):
            st.session_state._grade_unlocked = int(_desk["grade_unlocked"])
        if _desk.get("barem_ok"):
            st.session_state._barem_ok = _desk["barem_ok"]
        if str(_desk.get("barem_text") or "").strip():
            st.session_state._grade_barem_text = str(_desk["barem_text"])
            st.session_state.barem_text = str(_desk["barem_text"])
        if _desk.get("grade_exam_pick"):
            st.session_state.grade_exam_pick = _desk["grade_exam_pick"]
        _exam_kept = _unpack_named_files(_desk.get("exam_files"))
        _barem_kept = _unpack_named_files(_desk.get("barem_files"))
        if _exam_kept:
            st.session_state._grade_exam_files = _exam_kept
        if _barem_kept:
            st.session_state._grade_barem_files = _barem_kept
        for _shot_name, _shot_bag in (_desk.get("shots") or {}).items():
            _restored_shots = _unpack_shot_bag(_shot_bag)
            if _restored_shots:
                st.session_state[f"_shots_{_shot_name}"] = _restored_shots
        _photos_old = _photos_expired(_desk.get("photo_saved_at"))
        if _photos_old:
            st.session_state._photos_expired_notice = True
            st.session_state.pop("photo_saved_at", None)
        else:
            if _desk.get("photo_saved_at"):
                st.session_state.photo_saved_at = _desk.get("photo_saved_at")
            _calib_kept = _unpack_page_bag(_desk.get("calib_bag"))
            if _calib_kept:
                st.session_state.calib_bag = _calib_kept
            _grade_kept = _unpack_page_bag(_desk.get("grade_bag"))
            if _grade_kept:
                st.session_state.grade_bag = _grade_kept
        if isinstance(_desk.get("calib_cur"), int):
            st.session_state.calib_cur = _desk["calib_cur"]
        if str(_desk.get("class_name") or "").strip():
            st.session_state.class_name = str(_desk["class_name"])
        if isinstance(_desk.get("grade_rows"), list) and _desk["grade_rows"] and "grades" not in st.session_state:
            st.session_state.grades = _desk["grade_rows"]
        _pending_kept = _unpack_pending(_desk.get("grade_pending"))
        if (not _photos_old) and _pending_kept and _pending_kept.get("pages"):
            st.session_state._grade_pending = _pending_kept
        open_first_guide(_desk)
    if st.session_state.pop("_apply_prep_grade", False):
        _pg = st.session_state.get("prep_grade")
        if _pg:
            st.session_state.pf_grade = _pg
            _taught = st.session_state.get("pf_grades")
            if not isinstance(_taught, list) or _pg not in _taught:
                st.session_state.pf_grades = list(_taught or []) + [_pg]
            apply_suggested_language(_pg)
    if st.session_state.pop("_apply_exam_grade", False):
        _eg = st.session_state.get("exam_grade")
        if _eg:
            st.session_state.pf_grade = _eg
            _taught = st.session_state.get("pf_grades")
            if not isinstance(_taught, list) or _eg not in _taught:
                st.session_state.pf_grades = list(_taught or []) + [_eg]
            if _eg not in NO_SECTION_GRADES and st.session_state.get("exam_section") in SECTIONS:
                st.session_state.pf_section = st.session_state.exam_section
            apply_suggested_language(_eg)
    for _k in ("lesson", "exam"):
        if f"chat_id_{_k}" not in st.session_state:
            reset_chat(_k)
    _rs = st.session_state.pop("_restore", None)
    if _rs:
        for _k, _cid in zip(("lesson", "exam"), _rs):
            if _cid:
                try:
                    load_chat(_cid, _k)
                except Exception:
                    log.exception("restore chat")
        if _rs[0]:
            st.session_state._lesson_resume_done = True
        if _rs[1]:
            st.session_state._exam_resume_done = True
    if not st.session_state.get("draft_lesson") and not st.session_state.get("_lesson_resume_done"):
        st.session_state._lesson_resume_done = True
        try:
            for _cid, _title, _time, _typ in get_all_chats(user["owner"]):
                if _typ == "lesson" and load_draft(_cid):
                    load_chat(_cid, "lesson")
                    _draft = st.session_state.get("draft_lesson") or {}
                    st.session_state._lesson_resumed_title = _draft.get("title") or _title
                    break
        except Exception:
            log.exception("resume lesson")
    if not st.session_state.get("draft_exam") and not st.session_state.get("_exam_resume_done"):
        st.session_state._exam_resume_done = True
        try:
            for _cid, _title, _time, _typ in get_all_chats(user["owner"]):
                if _typ == "exam" and load_draft(_cid):
                    load_chat(_cid, "exam")
                    _draft = st.session_state.get("draft_exam") or {}
                    st.session_state._exam_resumed_title = _draft.get("title") or _title
                    break
        except Exception:
            log.exception("resume exam")
    _tk = st.session_state.get("_tok")
    if _tk:
        _cur = (st.session_state.get("chat_id_lesson", ""), st.session_state.get("chat_id_exam", ""))
        if st.session_state.get("_saved_chats") != _cur:
            session_save_chats(_tk, *_cur)
            st.session_state["_saved_chats"] = _cur

    # =====================================================================
    # القائمة الجانبية: الحساب + السجل
    # =====================================================================
    def _end_session():
        _t = st.session_state.get("_tok")
        if _t:
            session_drop(_t)
        st.session_state.clear()
        try:
            st.query_params.clear()
            st.query_params["out"] = "1"
        except Exception:
            pass


    with st.sidebar:
        if user["email"]:
            st.caption(f"👤 {user['email']}")
            st.caption("يبقى مكتبك مفتوحاً على هذا الجهاز حتى تضغط خروج.")
            if st.button("🚪 خروج", use_container_width=True):
                _end_session()
                st.rerun()
        else:
            st.caption("👤 أنت زائر. ادخل ببريدك ليحفظ مكتبك.")
            if st.button("📧 دخول ببريدي", use_container_width=True):
                _end_session()
                st.rerun()
        if LIMITS_ENABLED:
            st.caption(quota_line())
        if user.get("email"):
            if st.button("الاشتراك", use_container_width=True):
                st.session_state["_need_pay"] = True
                st.rerun()

        _pending_programme = st.session_state.pop("_pending_programme", None)
        if isinstance(_pending_programme, dict):
            _focus_lesson_programme(
                _pending_programme.get("subject"),
                _pending_programme.get("grade"),
                _pending_programme.get("section") or SECTION_NONE,
            )
        st.divider()
        st.subheader("📋 بيانات المادة")
        if prof("subject").strip() and prof("subject") != SUBJECT_CHOICES[0]:
            st.caption(f"المادة الحالية: {prof('subject')}. غيّرها من صفحة الجذاذة.")
        with st.expander("مادة أخرى"):
            st.text_input("اكتب اسم المادة", key="pf_subject", placeholder="مثال: التربية المدنية")
        st.session_state.pf_cycle = "إعدادي وثانوي"
        if st.session_state.pf_grade not in GRADES_SECONDARY:
            st.session_state.pf_grade = GRADES_SECONDARY[0]
        if not isinstance(st.session_state.get("pf_grades"), list) or not st.session_state.pf_grades:
            st.session_state.pf_grades = [st.session_state.pf_grade]
        st.multiselect("المستويات التي أدرّسها", GRADES_SECONDARY, key="pf_grades")
        taught = st.session_state.pf_grades or [st.session_state.pf_grade]
        if st.session_state.pf_grade not in taught:
            st.session_state.pf_grade = taught[0]
        st.selectbox("مستوى الحصة الحالية", taught, key="pf_grade", on_change=pick_current_grade)
        if st.session_state.get("_seen_pf_grade") and st.session_state._seen_pf_grade != st.session_state.pf_grade:
            st.session_state.prep_grade = st.session_state.pf_grade
            st.session_state.exam_grade = st.session_state.pf_grade
            follow_paper_language(st.session_state.pf_grade)
        st.session_state._seen_pf_grade = st.session_state.pf_grade
        if st.session_state.pf_grade in GRADES_SECONDARY:
            remember_taught_grade(st.session_state.pf_grade)
        if st.session_state.pf_grade not in NO_SECTION_GRADES:
            if st.session_state.pf_section not in SECTIONS:
                st.session_state.pf_section = SECTION_NONE
            st.selectbox("الشعبة / الاختصاص", SECTIONS, key="pf_section")
        apply_suggested_language(st.session_state.get("pf_grade"))
        st.selectbox("لغة المحتوى", ["العربية", "الفرنسية", "الإنجليزية"], key="pf_language", on_change=lock_language)
        st.selectbox("تصميم الورقة", list(DOC_DESIGNS), key="pf_doc_design",
                     help="يسري على الجذاذة والفرض وسلّم الإصلاح وجدول النقط والتقرير.")
        if st.session_state.get("_tok"):
            _desk_now = _desk_snapshot()
            if st.session_state.get("_saved_desk") != _desk_now:
                session_save_desk(st.session_state["_tok"], _desk_now)
                st.session_state["_saved_desk"] = _desk_now

        st.divider()
        st.subheader("📂 محفوظاتي")
        n1, n2 = st.columns(2)
        n1.button("➕ جذاذة", on_click=reset_chat, args=("lesson",), use_container_width=True)
        n2.button("➕ فرض", on_click=reset_chat, args=("exam",), use_container_width=True)
        for c_id, c_title, c_time, c_type in get_all_chats(user["owner"]):
            kind = "lesson" if c_type in ("lesson",) else "exam"
            row = st.columns([6, 1])
            row[0].button(f"{'📄' if kind == 'lesson' else '📝'} {c_title}", key=f"open_{c_id}", help=c_time,
                          on_click=load_chat, args=(c_id, kind), use_container_width=True)
            row[1].button("🗑", key=f"del_{c_id}", help="حذف", on_click=remove_chat, args=(c_id, kind))

        if user["email"]:
            st.divider()
            with st.expander("🔒 الخصوصية وبياناتي"):
                st.markdown(PRIVACY_TEXT)
                if CONTACT_EMAIL:
                    st.caption(f"للدعم: {CONTACT_EMAIL}")
                sure = st.checkbox("أؤكد حذف حسابي وكل محادثاتي نهائياً", key="confirm_delete")
                if st.button("🗑 احذف بياناتي", disabled=not sure, use_container_width=True):
                    delete_account_data(user["email"])
                    _end_session()
                    st.rerun()
            if ADMIN_EMAIL and user["email"] == ADMIN_EMAIL:
                with st.expander("🛠 لوحة المشرف"):
                    accs, n_chats = admin_stats()
                    st.write(f"عدد الأساتذة: {len(accs)} — عدد المحادثات: {n_chats}")
                    st.dataframe(pd.DataFrame(accs, columns=["البريد", "الاستعمال", "التسجيل"]), use_container_width=True)
                    pending = pending_payments()
                    st.write(f"طلبات الدفع المعلّقة: {len(pending)}")
                    for pay_id, email, plan, amount, method, status, created in pending:
                        st.caption(f"{pay_id} · {email} · {PAY_PLANS.get(plan, {}).get('label', plan)} · {amount} د · {method} · {created}")
                        if st.button("فعّل هذا الاشتراك", key=f"admin_pay_{pay_id}", use_container_width=True):
                            if activate_payment(pay_id):
                                st.success("فُعّل الاشتراك.")
                                st.rerun()
                    voices = admin_voices()
                    st.write(f"أصوات الأساتذة: {len(voices)}")
                    for voice_id, email, kind, note, named, display_name, created, reply, replied in voices:
                        who = display_name if named and display_name else "بلا اسم"
                        st.caption(f"{created} · {email} · {VOICE_LABELS.get(kind, kind)} · {who}")
                        if note:
                            st.write(note)
                        if reply:
                            st.caption(f"رد سابق: {reply}")
                        st.text_area("رد المكتب", key=f"admin_voice_reply_{voice_id}", height=70, max_chars=VOICE_NOTE_MAX)
                        if st.button("أرسل الرد", key=f"admin_voice_send_{voice_id}", use_container_width=True):
                            if reply_voice(voice_id, st.session_state.get(f"admin_voice_reply_{voice_id}", "")):
                                st.success("وصل الرد إلى مكتب الأستاذ.")
                                st.rerun()
                            else:
                                st.error("اكتب الرد ثم أرسله.")
                    _ev = events_summary()
                    if _ev:
                        _df = pd.DataFrame(_ev, columns=["أستاذ", "النوع", "نجاح", "رموز", "الوقت", "الخطأ"])
                        st.write(f"نداءات الذكاء: {len(_df)} — الفاشلة: {int((_df['نجاح'] == 0).sum())} — الرموز: {int(_df['رموز'].sum()):,}")
                        st.dataframe(_df.groupby("أستاذ").agg(نداءات=("النوع", "count"), رموز=("رموز", "sum")).reset_index(), use_container_width=True)
                        _bad = _df[_df["نجاح"] == 0].tail(10)
                        if len(_bad):
                            st.caption("آخر الأخطاء")
                            st.dataframe(_bad[["الوقت", "النوع", "الخطأ"]], use_container_width=True)

    # =====================================================================
    # التبويبات
    # =====================================================================
    if LIMITS_ENABLED:
        st.markdown(f'<div class="desk-note"><strong>حد هذا الشهر.</strong> {quota_line()}</div>', unsafe_allow_html=True)
    if st.session_state.pop("_pay_ok", False):
        st.success("تم الدفع. اشتراكك مفعّل، ومكتبك محفوظ.")
    if st.session_state.pop("_pay_fail", False):
        st.error("تعذر تأكيد الدفع. أعد المحاولة أو استعمل التحويل.")
    if user.get("email") and (st.session_state.get("_need_pay") or quota_left("lesson") == 0 or quota_left("exam") == 0 or quota_left("paper") == 0):
        with st.expander("الاشتراك ومتابعة العمل", expanded=True):
            subscription_box("desk")
    st.markdown(
        '<div class="desk-note">جذاذاتك وفروضك وعلاماتك تبقى ما دام حسابك موجوداً. صور أوراق التلاميذ تُحفظ 14 يوماً ثم تُحذف. أوراقك لا تُستخدم لتدريب عام.</div>',
        unsafe_allow_html=True,
    )
    if st.session_state.pop("_photos_expired_notice", False):
        st.caption("حُذفت صور أوراق التلاميذ بعد 14 يوماً. العلامات بقيت.")
    if not prof("subject").strip():
        st.caption("اختر المادة أولاً. بعدها تظهر المحاور، ثم الدروس.")

    if identity_ready():
        st.caption(f"على الورقة: {prof('name')} · {prof('school')}")
        with st.expander("عدّل الاسم أو المعهد", expanded=False):
            _idn = st.text_input("الاسم واللقب", value=prof("name"), key="identity_name_edit")
            _ids = st.text_input("المعهد أو المدرسة", value=prof("school"), key="identity_school_edit")
            if st.button("احفظ التعديل", key="identity_edit_save", use_container_width=True):
                if save_identity(_idn, _ids):
                    st.rerun()
                else:
                    st.warning("اكتب الاسم واسم المعهد.")
    else:
        with st.expander("اسمك ومعهدك على الورقة", expanded=False):
            st.caption("أول مرة فقط. اكتبهما كما تريد ظهورهما على الجذاذة والفرض، بالعربية أو بالفرنسية. بعد ذلك يظهران وحدهما، ويمكنك تعديلهما.")
            ic1, ic2 = st.columns(2)
            _idn = ic1.text_input("الاسم واللقب", key="identity_name")
            _ids = ic2.text_input("المعهد أو المدرسة", key="identity_school", placeholder="مثال: المعهد الثانوي بقرطاج")
            if st.button("احفظ الاسم والمعهد", type="primary", key="identity_save", use_container_width=True):
                if save_identity(_idn, _ids):
                    st.rerun()
                else:
                    st.warning("اكتب الاسم واسم المعهد قبل إخراج الورقة.")

    tab_lesson, tab_exam, tab_grader, tab_profile = st.tabs(["📄 جذاذاتي", "📝 فروضي", "🔍 تصحيح الأوراق", "👤 ملفي"])
    st.caption("اختر الدرس، راجع المسودة، ثم حمّلها.")


    # ---------- ملفي (يُنفَّذ أولاً لتكون القيم محدّثة) ----------
    def profile_ui():
        st.subheader("ملفي البيداغوجي")
        st.caption("اسمك ومعهدك يظهران على الورقة. الطريقة تُقترح بعد عملك، وأنت تعتمدها.")
        c1, c2 = st.columns(2)
        c1.text_input("الاسم واللقب (يظهر في الوثائق)", key="pf_name")
        c2.text_input("المؤسسة", key="pf_school")
        st.caption("المادة والمستوى تختارهما من صفحة الجذاذة. اللغة تتبع المادة والمستوى، ويمكنك تغييرها هنا.")
        _lesson_saved = current_lesson_method()
        _exam_saved = current_exam_method()
        _grade_saved = current_grading_method()
        if _lesson_saved or _exam_saved or _grade_saved:
            st.caption("طريقة محفوظة لهذه المادة وهذا المستوى. الحصة والفرض والتصحيح التالية تُبنى عليها، ويمكنك تعديلها.")
        with st.expander("إن شئت، أكمل طريقتك هنا"):
            st.caption("هذه الخانات تساعد. المكتب يتعلم أيضاً من الجذاذة والفرض والأوراق التي تعتمدها.")
            st.slider("درجة الإبداع", 0.1, 1.0, step=0.1, key="pf_creativity", help="0.1 دقيق جداً (رياضيات)، 1.0 إبداعي (تاريخ)")
            color_picker_ui("profile")
            pc1, pc2 = st.columns([3, 1])
            with pc1:
                preset = st.selectbox("قالب جاهز حسب المجال (اختياري، تعدّله كما تشاء)", [PRESET_NONE] + list(PRESETS), key="preset_pick")
            with pc2:
                st.write("")
                preset_go = st.button("تطبيق القالب", key="preset_go", use_container_width=True)
            if preset_go and preset != PRESET_NONE:
                st.session_state["replace_method_lesson"] = PRESETS[preset]["lesson"]
                st.session_state["replace_method_exam"] = PRESETS[preset]["exam"]
                st.rerun()
            for kind, label, ph in (
                ("lesson", "طريقتي في تحضير الدرس", "مثال: أبدأ بوضعية انطلاق، ثم سند ووثيقة، ثم أنشطة، وأختم بتقييم من 3 أسئلة."),
                ("exam", "طريقتي في بناء الامتحان", "مثال: جزء للمعرفة (8 ن)، جزء للتطبيق (8 ن)، ووضعية إدماجية (4 ن)."),
                ("grading", "طريقتي في التصحيح", "مثال: أخصم نصف نقطة على الإملاء، ولا أعطي العلامة كاملة دون تعليل، وأحتسب المنهجية."),
            ):
                replace = st.session_state.pop(f"replace_method_{kind}", None)
                if replace:
                    st.session_state[f"pf_method_{kind}"] = replace
                pending = st.session_state.pop(f"pending_method_{kind}", None)
                if pending:
                    cur = st.session_state.get(f"pf_method_{kind}", "").strip()
                    st.session_state[f"pf_method_{kind}"] = (cur + "\n\n" if cur else "") + pending
                st.text_area(label, key=f"pf_method_{kind}", height=140, placeholder=ph)
            st.text_area("ملاحظات خاصة (مؤسستي، منهاجي، تفضيلاتي...)", key="pf_notes", height=90)
            kind_label = st.radio("قلّد طريقتي من وثيقة سابقة", ["جذاذة", "امتحان"], horizontal=True, key="mimic_kind")
            st.caption("اضغط «صوّر الصفحة» وضع الورقة داخل الإطار. تحتها صور وملفات.")
            imgs = capture_sources("mimic", file_label="📁 أو اختر صورة أو PDF أو أي ملف")
            if st.button("🔍 حلّل أسلوبي", key="mimic_go"):
                if not imgs:
                    st.warning("ارفع ملفاً واحداً على الأقل.")
                else:
                    with st.spinner("جاري تحليل أسلوبك..."):
                        try:
                            res = extract_style([f.getvalue() for f in imgs if is_image_name(f.name)], kind_label,
                                                [t for t in (doc_to_text(f.name, f.getvalue()) for f in imgs if not is_image_name(f.name)) if t])
                            st.session_state["pending_method_" + ("lesson" if kind_label == "جذاذة" else "exam")] = res
                            st.rerun()
                        except Exception as e:
                            log.exception("mimic")
                            st.error(friendly_error(e))
            st.caption("يُضاف الوصف إلى خانة «طريقتي» أعلاه لتراجعه وتعدّله قبل الحفظ.")

        if st.button("💾 حفظ ملفي", type="primary", key="save_profile"):
            if str(st.session_state.get("pf_name") or "").strip() and str(st.session_state.get("pf_school") or "").strip():
                st.session_state.pf_identity_ok = True
            if user["email"]:
                save_profile(user["email"], {k: st.session_state.get(f"pf_{k}", PROFILE_DEFAULTS[k]) for k in PROFILE_DEFAULTS})
                st.success("تم حفظ ملفك ✅")
            else:
                st.info("أنت زائر: التعديلات مطبّقة في هذه الجلسة فقط. ادخل ببريدك لحفظ ملفك.")
        voice_box()


    with tab_profile:
        profile_ui()

    LANG = prof("language")

    # ---------- الجذاذة ----------
    MIXED_NEXT_SUBJECTS = {"اللغة العربية", "اللغة الفرنسية", "اللغة الإنجليزية"}


    def _next_lesson_step(subject, grade, section, axis, lesson):
        hints = shown_hints(subject, grade, section)
        if not hints:
            return {"kind": "empty"}
        axes = list(hints)
        generic = len(axes) == 1 and is_generic_axis(axes[0])
        if axis not in hints:
            matched_axis = next((name for name in axes if same_title(name, axis)), None)
            if matched_axis:
                axis = matched_axis
            elif generic:
                axis = axes[0]
            else:
                return {"kind": "manual"}
        lessons = list(hints.get(axis) or [])
        if lesson not in lessons:
            matched_lesson = next((item for item in lessons if same_title(item, lesson)), None)
            if matched_lesson:
                lesson = matched_lesson
            else:
                return {"kind": "custom"}
        if lessons.index(lesson) + 1 < len(lessons):
            return {"kind": "lesson", "axis": axis, "lesson": lessons[lessons.index(lesson) + 1], "generic": generic}
        if subject in MIXED_NEXT_SUBJECTS and not generic:
            return {"kind": "axis_end", "axis": axis, "generic": False}
        if axes.index(axis) + 1 < len(axes):
            nxt = axes[axes.index(axis) + 1]
            first = (hints.get(nxt) or [None])[0]
            if first:
                return {"kind": "axis", "axis": nxt, "lesson": first, "generic": False}
        return {"kind": "end"}


    def _remember_lesson_progress(axis, lesson, custom=False):
        sig = _lesson_sig()
        bag = dict(st.session_state.get("lesson_progress") or {})
        bag[sig] = {"axis": str(axis or ""), "lesson": str(lesson or ""), "custom": bool(custom), "sig": sig}
        st.session_state.lesson_progress = bag
        st.session_state._lesson_built = dict(bag[sig])
        st.session_state.pop("_lesson_pending_progress", None)


    def _commit_pending_lesson_progress():
        pending = st.session_state.get("_lesson_pending_progress")
        if isinstance(pending, dict) and str(pending.get("lesson") or "").strip():
            _remember_lesson_progress(pending.get("axis"), pending.get("lesson"), custom=pending.get("custom"))


    def _sig_parts(sig):
        parts = str(sig or "").split("|")
        if len(parts) == 3 and parts[0] and parts[1]:
            return parts[0], parts[1], parts[2] or SECTION_NONE
        return None


    def _built_lesson_ref():
        sig = _lesson_sig()
        draft = st.session_state.get("draft_lesson") or {}
        saved = draft.get("_programme") if isinstance(draft, dict) and isinstance(draft.get("_programme"), dict) else None
        if not saved and isinstance(draft, dict) and draft.get("title"):
            saved = _find_lesson_programme(draft.get("title"), draft.get("field"))
        if isinstance(saved, dict) and str(saved.get("lesson") or "").strip():
            section = saved.get("section") or SECTION_NONE
            if saved.get("grade") in NO_SECTION_GRADES:
                section = SECTION_NONE
            return {
                "axis": saved.get("axis"),
                "lesson": saved.get("lesson"),
                "custom": bool(saved.get("custom")),
                "sig": _lesson_sig(saved.get("subject") or prof("subject"), saved.get("grade"), section),
            }
        built = st.session_state.get("_lesson_built")
        if isinstance(built, dict) and str(built.get("lesson") or "").strip():
            built_sig = str(built.get("sig") or "")
            if built_sig == sig:
                return built
        last = (st.session_state.get("lesson_progress") or {}).get(sig)
        if isinstance(last, dict) and str(last.get("lesson") or "").strip():
            return last
        title = str(draft.get("title") or "").strip()
        field = str(draft.get("field") or "").strip()
        grade = st.session_state.get("prep_grade") or prof("grade")
        section = st.session_state.get("prep_section") or SECTION_NONE
        hints = shown_hints(prof("subject"), grade, section)
        if title and hints:
            if field:
                for axis, lessons in hints.items():
                    if same_title(axis, field) and any(same_title(title, item) for item in (lessons or [])):
                        shown_lesson = next(item for item in lessons if same_title(title, item))
                        return {"axis": axis, "lesson": shown_lesson, "custom": False, "sig": sig}
            for axis, lessons in hints.items():
                shown_lesson = next((item for item in (lessons or []) if same_title(title, item)), None)
                if shown_lesson:
                    return {"axis": axis, "lesson": shown_lesson, "custom": False, "sig": sig}
        axis = st.session_state.get(f"prep_axis_pick|{sig}")
        lesson = st.session_state.get(f"prep_lesson_pick|{sig}|{axis}") if axis else None
        if not axis and hints and len(hints) == 1:
            axis = next(iter(hints))
            lesson = st.session_state.get(f"prep_lesson_pick|{sig}|{axis}")
        return {"axis": axis or field, "lesson": lesson or title, "custom": False, "sig": sig}


    def _next_lesson_html(step, after_draft=False):
        kind = (step or {}).get("kind")
        if kind == "lesson":
            axis_line = "" if step.get("generic") else f"<p>المحور: {html.escape(step.get('axis') or '')}</p>"
            tail = "راجعه، ثم اضغط حضّر الحصة التالية. المسودة تُبنى بعد موافقتك." if after_draft else "يمكنك تغييره قبل بناء المسودة."
            return (
                '<div class="paper-card"><div class="paper-kicker">الحصة التالية</div>'
                f"<h3>الدرس التالي: {html.escape(step.get('lesson') or '')}</h3>"
                f"{axis_line}<p>{tail}</p></div>"
            )
        if kind == "axis":
            tail = "راجعه، ثم اضغط حضّر الحصة التالية. المسودة تُبنى بعد موافقتك." if after_draft else "يمكنك تغييره قبل بناء المسودة."
            return (
                '<div class="paper-card"><div class="paper-kicker">الحصة التالية</div>'
                f"<h3>انتهى هذا المحور. التالي: {html.escape(step.get('axis') or '')}</h3>"
                f"<p>أول درس فيه: {html.escape(step.get('lesson') or '')}</p>"
                f"<p>{tail}</p></div>"
            )
        if kind == "axis_end":
            return (
                '<div class="paper-card"><div class="paper-kicker">الحصة التالية</div>'
                "<h3>انتهى هذا الباب.</h3>"
                "<p>اختر الباب التالي أو درساً آخر. القرار يبقى لك.</p></div>"
            )
        if kind == "end":
            return (
                '<div class="paper-card"><div class="paper-kicker">الحصة التالية</div>'
                "<h3>هذا آخر درس في قائمة هذا المستوى.</h3>"
                "<p>اختر درساً آخر، أو اكتبه بنفسك.</p></div>"
            )
        if kind == "empty":
            return (
                '<div class="paper-card"><div class="paper-kicker">الحصة التالية</div>'
                "<h3>اكتب الدرس التالي بنفسك.</h3>"
                "<p>قائمة هذا المستوى وهذه المادة غير محمّلة هنا.</p></div>"
            )
        if kind in ("custom", "manual"):
            return (
                '<div class="paper-card"><div class="paper-kicker">الحصة التالية</div>'
                "<h3>اختر الدرس التالي من القائمة، أو اكتبه.</h3>"
                "<p>هذا العنوان ليس في قائمة البرنامج، لذلك لا يُقترح درس بعده.</p></div>"
            )
        return ""


    def _apply_next_lesson(step, subject=None, grade=None, section=None):
        if not step or step.get("kind") not in ("lesson", "axis"):
            return False
        subject = subject or prof("subject")
        grade = grade or st.session_state.get("prep_grade") or prof("grade")
        section = section or st.session_state.get("prep_section") or SECTION_NONE
        if grade in NO_SECTION_GRADES:
            section = SECTION_NONE
        current_section = st.session_state.get("prep_section") or SECTION_NONE
        if grade in NO_SECTION_GRADES:
            current_section = SECTION_NONE
        if subject != prof("subject") or grade != (st.session_state.get("prep_grade") or prof("grade")) or section != current_section:
            st.session_state._pending_programme = {"subject": subject, "grade": grade, "section": section}
        sig = _lesson_sig(subject, grade, section)
        st.session_state[f"prep_axis_pick|{sig}"] = step["axis"]
        st.session_state[f"prep_lesson_pick|{sig}|{step['axis']}"] = step["lesson"]
        return True


    def _propose_next_lesson():
        if st.session_state.get("draft_lesson") or st.session_state.get("_lesson_pending_progress"):
            return
        grade = st.session_state.get("prep_grade") or prof("grade")
        section = st.session_state.get("prep_section") or SECTION_NONE
        if grade not in NO_SECTION_GRADES and section not in SECTIONS:
            section = SECTION_NONE
        sig = _lesson_sig(prof("subject"), grade, section)
        last = (st.session_state.get("lesson_progress") or {}).get(sig)
        if not isinstance(last, dict) or not str(last.get("lesson") or "").strip():
            st.session_state.pop("_lesson_next_hint", None)
            return
        step = _next_lesson_step(prof("subject"), grade, section, last.get("axis"), last.get("lesson"))
        st.session_state._lesson_next_hint = step
        if step.get("kind") not in ("lesson", "axis"):
            return
        axis_now = st.session_state.get(f"prep_axis_pick|{sig}")
        lesson_now = st.session_state.get(f"prep_lesson_pick|{sig}|{axis_now}") if axis_now else None
        if not axis_now:
            hints = shown_hints(prof("subject"), grade, section)
            if len(hints) == 1:
                axis_now = next(iter(hints))
                lesson_now = st.session_state.get(f"prep_lesson_pick|{sig}|{axis_now}")
        if lesson_now in (None, "", last.get("lesson"), step.get("lesson")):
            _apply_next_lesson(step)


    def _advance_lesson_pick():
        """Move the prep form to the next official lesson, if the lists are showing."""
        ref = _built_lesson_ref()
        parts = _sig_parts(ref.get("sig")) or (
            prof("subject"),
            st.session_state.get("prep_grade") or prof("grade"),
            st.session_state.get("prep_section") or SECTION_NONE,
        )
        step = _next_lesson_step(parts[0], parts[1], parts[2], ref.get("axis"), ref.get("lesson"))
        if _apply_next_lesson(step, parts[0], parts[1], parts[2]):
            st.session_state._lesson_advanced = "axis" if step.get("kind") == "axis" else "next"
            st.session_state._lesson_next_hint = step
            return
        st.session_state._lesson_advanced = step.get("kind") or "manual"
        st.session_state._lesson_next_hint = step


    with tab_lesson:
        _subj = prof("subject") or "مادتك"
        _lvl = grade_label()
        _has_draft = bool(st.session_state.get("draft_lesson"))
        _hero = (
            "الورقة أمامك. عدّل ما لا يناسب قسمك، ثم حمّلها. القرار يبقى لك."
            if _has_draft else
            "اختر الدرس من البرنامج، أو اكتبه إن لم تجده. المسودة تخرج بعدها، وأنت تعدّلها قبل الطباعة."
        )
        st.markdown(
            f"""<div class="desk-hero">
            <div class="kicker">حصة اليوم · {_subj} · {_lvl}</div>
            <h2>{"راجع جذاذتك" if _has_draft else "حضّر حصتي"}</h2>
            <p>{_hero}</p>
            </div>""",
            unsafe_allow_html=True,
        )
        if st.session_state.get("_lesson_resumed_title") and _has_draft:
            st.caption(f"عدت إلى آخر جذاذة: {st.session_state._lesson_resumed_title}")
        if not _has_draft and st.session_state.get("_lesson_advanced") in ("next", "axis", "axis_end", "end", "empty", "custom", "manual"):
            _adv_html = _next_lesson_html(st.session_state.get("_lesson_next_hint") or {"kind": st.session_state.get("_lesson_advanced")}, after_draft=False)
            if _adv_html:
                st.markdown(_adv_html, unsafe_allow_html=True)
        if not _has_draft:
            st.markdown(
                """<div class="paper-card">
                <div class="paper-kicker">عرض الدرس</div>
                <h3>بعد مراجعة الجذاذة يظهر عرض الدرس.</h3>
                <p>الجذاذة ورقتك.</p>
                </div>""",
                unsafe_allow_html=True,
            )

        def _lesson_form(rebuild=False):
            with st.container(border=True):
                st.markdown("#### بيانات الحصة")
                if first_guide_on() and not rebuild:
                    show_first_guide("اختر المادة، ثم المستوى، ثم الدرس، ثم ابنِ المسودة.")
                else:
                    st.caption("اختر المادة، ثم المستوى، ثم المحور، ثم الدرس. بعدها اضغط ابنِ المسودة.")
                if st.session_state.get("subj_pick") not in SUBJECT_CHOICES:
                    st.session_state.subj_pick = prof("subject") if prof("subject") in SUBJECT_CHOICES else SUBJECT_CHOICES[0]
                st.selectbox("المادة", SUBJECT_CHOICES, key="subj_pick", on_change=pick_subject)
                if st.session_state.get("prep_grade") not in GRADES_SECONDARY:
                    st.session_state.prep_grade = prof("grade") if prof("grade") in GRADES_SECONDARY else GRADES_SECONDARY[0]
                g1, g2 = st.columns(2)
                prep_grade = g1.selectbox("مستوى هذه الحصة", GRADES_SECONDARY, key="prep_grade", on_change=pick_prep_grade)
                prep_duration = g2.selectbox("مدة الحصة", ["55 دقيقة", "ساعة", "ساعتان"], key="prep_duration")
                prep_section = SECTION_NONE
                if prep_grade not in NO_SECTION_GRADES:
                    if st.session_state.get("prep_section") not in SECTIONS:
                        st.session_state.prep_section = prof("section") if prof("section") in SECTIONS else SECTION_NONE
                    prep_section = st.selectbox("شعبة هذه الحصة", SECTIONS, key="prep_section")
                if not rebuild:
                    _propose_next_lesson()
                    _hint = st.session_state.get("_lesson_next_hint")
                    if _hint and not st.session_state.get("_lesson_advanced"):
                        _hint_html = _next_lesson_html(_hint, after_draft=False)
                        if _hint_html:
                            st.markdown(_hint_html, unsafe_allow_html=True)
                hints = shown_hints(prof("subject"), prep_grade, prep_section) if prof("subject").strip() and prof("subject") != SUBJECT_CHOICES[0] else {}
                hint_sig = f"{prof('subject')}|{prep_grade}|{prep_section}"
                if not prof("subject").strip() or prof("subject") == SUBJECT_CHOICES[0]:
                    st.info("اختر المادة أولاً. بعدها تظهر المحاور، ثم الدروس.")
                    prep_axis, prep_title = "", ""
                elif hints:
                    axes = list(hints)
                    generic_axis = len(axes) == 1 and is_generic_axis(axes[0])
                    if generic_axis:
                        st.caption("دروس البرنامج لهذا المستوى. اضغط الدرس، أو اكتبه إن أردت إضافة درس.")
                        prep_axis = axes[0]
                        lesson_options = hints[prep_axis] + ["أكتب درساً آخر"]
                        lesson_key = f"prep_lesson_pick|{hint_sig}|{prep_axis}"
                        if st.session_state.get(lesson_key) not in lesson_options:
                            st.session_state.pop(lesson_key, None)
                        lesson_pick = st.selectbox("الدرس", lesson_options, key=lesson_key)
                        prep_title = st.text_input("اكتب الدرس", key="prep_lesson") if lesson_pick == "أكتب درساً آخر" else lesson_pick
                    else:
                        st.caption("محاور ودروس البرنامج لهذا المستوى. اضغط فقط، واكتب إن أردت إضافة محور أو درس.")
                        axis_options = axes + ["أكتب بنفسي"]
                        axis_key = f"prep_axis_pick|{hint_sig}"
                        if st.session_state.get(axis_key) not in axis_options:
                            st.session_state.pop(axis_key, None)
                        axis_pick = st.selectbox("المحور", axis_options, key=axis_key)
                        prep_axis = st.text_input("اكتب المحور", key="prep_axis") if axis_pick == "أكتب بنفسي" else axis_pick
                        if axis_pick == "أكتب بنفسي":
                            prep_title = st.text_input("الدرس", key="prep_lesson", placeholder="عنوان الدرس")
                        else:
                            lesson_options = hints[axis_pick] + ["أكتب درساً آخر"]
                            lesson_key = f"prep_lesson_pick|{hint_sig}|{axis_pick}"
                            if st.session_state.get(lesson_key) not in lesson_options:
                                st.session_state.pop(lesson_key, None)
                            lesson_pick = st.selectbox("الدرس", lesson_options, key=lesson_key)
                            prep_title = st.text_input("اكتب الدرس", key="prep_lesson") if lesson_pick == "أكتب درساً آخر" else lesson_pick
                elif not subject_taught(prof("subject"), prep_grade, prep_section):
                    st.caption("هذه المادة لا تُدرَّس في هذا المستوى. اختر مادة أخرى.")
                    prep_axis, prep_title = "", ""
                else:
                    st.caption("لهذا المستوى وهذه المادة تكتب المحور والدرس بنفسك.")
                    p1, p2 = st.columns(2)
                    prep_axis = p1.text_input("المحور", key="prep_axis", placeholder="مثال: الأعداد والحساب")
                    prep_title = p2.text_input("الدرس", key="prep_lesson", placeholder="عنوان الدرس")
                prep_source = st.radio("مصدر المحتوى", ["أعتمد على البرنامج وعنوان الدرس", "أرفع صفحات من الكتاب أو صورة"],
                                       horizontal=True, key="prep_source")
                prep_files = []
                if prep_source.startswith("أرفع"):
                    st.caption("اضغط «صوّر الصفحة» وضع الورقة داخل الإطار.")
                    prep_files = capture_sources("prep_lesson", file_label="📁 أو اختر صورة أو PDF أو أي ملف")
                prep_note = st.text_input("ملاحظة قصيرة (اختياري)", key="prep_note", placeholder="مثال: ركّز على التمارين")
                _go = "أعد بناء المسودة" if rebuild else "ابنِ المسودة"
                st.caption(f"لغة هذه الجذاذة: {paper_language_for(prep_grade)}. تتبع المادة والمستوى.")
                if st.button(_go, type="secondary" if rebuild else "primary", key="prep_go", use_container_width=True):
                    if not prof("subject").strip():
                        st.warning("اختر المادة من صفحة الجذاذة أولاً.")
                    elif not str(prep_title or "").strip():
                        st.warning("اختر الدرس أو اكتبه أولاً.")
                    elif prep_source.startswith("أرفع") and not prep_files:
                        st.warning("ارفع صفحة واحدة على الأقل، أو اختر الاعتماد على عنوان الدرس.")
                    else:
                        st.session_state._apply_prep_grade = True
                        st.session_state.pop("_lesson_advanced", None)
                        st.session_state.pop("_lesson_next_hint", None)
                        _hints_now = shown_hints(prof("subject"), prep_grade, prep_section)
                        _axis_now = str(prep_axis or "").strip()
                        _title_now = str(prep_title or "").strip()
                        _custom_now = True
                        if _hints_now:
                            if _axis_now in _hints_now and _title_now in (_hints_now.get(_axis_now) or []):
                                _custom_now = False
                            elif len(_hints_now) == 1:
                                _only = next(iter(_hints_now))
                                if _title_now in (_hints_now.get(_only) or []):
                                    _axis_now = _only
                                    _custom_now = False
                        st.session_state._lesson_pending_progress = {
                            "axis": _axis_now, "lesson": _title_now, "custom": _custom_now,
                        }
                        _sec = prep_section if prep_grade not in NO_SECTION_GRADES else SECTION_NONE
                        _level = prep_grade if prep_grade in NO_SECTION_GRADES or _sec in ("", SECTION_NONE) else f"{prep_grade} {_sec}"
                        bits = [
                            f"ابنِ جذاذة كاملة للدرس: {str(prep_title).strip()}.",
                            f"المستوى: {_level}.",
                            f"مدة الحصة: {prep_duration}.",
                        ]
                        if str(prep_axis or "").strip():
                            bits.append(f"المحور: {str(prep_axis).strip()}.")
                        if prep_note.strip():
                            bits.append(f"ملاحظة الأستاذ: {prep_note.strip()}.")
                        bits.append("استعمل القالب: الأهداف، التمهيد، الأنشطة، التقويم، الزمن، الموارد. وزّع الزمن بحيث يساوي مدة الحصة.")
                        st.session_state["force_turn_lesson"] = (" ".join(bits), prep_files)
                        st.session_state["_shots_prep_lesson"] = []
                        st.session_state.pop("_lesson_resumed_title", None)
                        st.rerun()

        if _has_draft:
            st.markdown(
                """<div class="ready-strip">
                <strong>الجذاذة جاهزة للمراجعة.</strong>
                <span> المسودة وفّرت عليك الكتابة من الصفر. بقي التعديل والاعتماد، ثم التحميل.</span>
                </div>""",
                unsafe_allow_html=True,
            )
            preview_lesson(LANG, False, "draft")
            _lesson_edit_open = bool(st.session_state.get("_shots_chat_lesson"))
            with st.expander("عدّل بالكلام", expanded=_lesson_edit_open):
                st.caption("اكتب التعديل كما تقوله لزميل: أضف مثالاً، اختصر التمهيد، غيّر التقويم.")
                workshop("lesson", "اطلب تعديلاً على الجذاذة...", lesson_system, LessonTurn, prof("creativity"), handle_forced=False)
            lesson_attach = st.checkbox("إرفاق صور الصفحات كملحق", key="lesson_attach")
            color_picker_ui("lesson")
            lesson_drawing_ui(LANG)
            preview_lesson(LANG, lesson_attach, "export")
            _saved_lesson_method = current_lesson_method()
            if _saved_lesson_method:
                st.caption("طريقة محفوظة لهذه المادة وهذا المستوى. الحصة التالية تُبنى عليها.")
            if st.session_state.pop("_lesson_method_saved", False):
                st.success("حُفظت طريقتك لهذه المادة وهذا المستوى.")
            if st.button("أحفظ هذه الطريقة للحصص القادمة", key="lesson_keep_method", use_container_width=True):
                summary = summarize_lesson_method(st.session_state.get("draft_lesson"))
                st.session_state.lesson_method_draft = summary
                st.session_state.lesson_method_edit = summary
                st.rerun()
            if st.session_state.get("lesson_method_draft"):
                if "lesson_method_edit" not in st.session_state:
                    st.session_state.lesson_method_edit = st.session_state.lesson_method_draft
                st.text_area("هذه طريقتك في هذه الجذاذة. عدّلها ثم اعتمدها.", key="lesson_method_edit", height=160)
                if st.button("اعتمد هذه الطريقة", type="primary", key="lesson_method_save", use_container_width=True):
                    save_lesson_method(st.session_state.get("lesson_method_edit"))
                    st.session_state.pop("lesson_method_draft", None)
                    st.session_state.pop("lesson_method_edit", None)
                    st.session_state._lesson_method_saved = True
                    st.rerun()
            _built_ref = _built_lesson_ref()
            _built_parts = _sig_parts(_built_ref.get("sig")) or (
                prof("subject"),
                st.session_state.get("prep_grade") or prof("grade"),
                st.session_state.get("prep_section") or SECTION_NONE,
            )
            _next_step = _next_lesson_step(
                _built_parts[0],
                _built_parts[1],
                _built_parts[2],
                _built_ref.get("axis"),
                _built_ref.get("lesson"),
            )
            _next_html = _next_lesson_html(_next_step, after_draft=True)
            if _next_html:
                st.markdown(_next_html, unsafe_allow_html=True)
            n1, n2 = st.columns(2)
            if n1.button("حضّر الحصة التالية", type="primary", use_container_width=True, key="next_lesson"):
                _advance_lesson_pick()
                reset_chat("lesson")
                st.session_state._lesson_resume_done = True
                st.session_state.pop("lesson_deck", None)
                st.session_state.pop("_lesson_resumed_title", None)
                st.rerun()
            n2.caption("تبقى المادة والمستوى والمدة. الاختيار ينتقل، والمسودة تُبنى بعد موافقتك.")
            with st.expander("غيّر الدرس أو أعد البناء", expanded=bool(st.session_state.get("_shots_prep_lesson"))):
                _lesson_form(rebuild=True)
        else:
            _lesson_form(rebuild=False)
            preview_lesson(LANG, False)
        _forced_lesson = st.session_state.pop("force_turn_lesson", None)
        if _forced_lesson:
            run_turn("lesson", _forced_lesson[0], _forced_lesson[1], lesson_system, LessonTurn, prof("creativity"), bill=True)

    # ---------- الامتحان ----------
    with tab_exam:
        _subj = prof("subject") or "مادتك"
        _has_exam = bool(st.session_state.get("draft_exam"))
        _exam_grade = st.session_state.get("exam_grade") or st.session_state.get("prep_grade") or prof("grade")
        st.markdown(
            f"""<div class="desk-hero">
            <div class="kicker">فرض اليوم · {_subj} · {_exam_grade}</div>
            <h2>{"راجع فرضك وسلّمه" if _has_exam else "حضّر فرضك"}</h2>
            <p>{"راجع ورقة التلميذ وورقة الإصلاح قبل الطباعة." if _has_exam else "اختر الدروس ونوع الفرض. تخرج ورقة التلميذ وورقة الإصلاح معاً، وأنت تعدّلهما قبل الطباعة."}</p>
            </div>""",
            unsafe_allow_html=True,
        )
        if st.session_state.get("_exam_resumed_title") and _has_exam:
            st.caption(f"عدت إلى آخر فرض: {st.session_state._exam_resumed_title}")

        def _exam_method_box():
            saved = ""
            methods = prof("exam_methods")
            if isinstance(methods, dict):
                saved = str(methods.get(exam_method_key()) or "").strip()
            if st.session_state.pop("_exam_method_saved", False):
                st.success("حُفظت طريقتك لهذه المادة وهذا المستوى.")
            if saved:
                st.caption("طريقة محفوظة لهذه المادة وهذا المستوى. الفرض التالي يُبنى عليها.")
            _past_open = bool(st.session_state.get("_shots_exam_past"))
            with st.expander("إن شئت، أبني على فروضك السابقة", expanded=_past_open):
                st.caption("اختياري. فرضان من نفس المادة والمستوى يكفيان. ارفع ورقة فارغة بلا أسماء تلاميذ. نستخرج طريقتك فقط، ولا ننسخ أسئلة الفرض القديم.")
                st.caption("اضغط «صوّر الصفحة» وضع الورقة داخل الإطار.")
                past_files = capture_sources("exam_past", file_label="📁 أو اختر صورة أو PDF أو Word")
                if st.button("افهم طريقتي", key="exam_past_go", use_container_width=True):
                    if not past_files:
                        st.warning("ارفع فرضاً واحداً على الأقل، أو تابع بهيكل المادة.")
                    else:
                        with st.spinner("أقرأ طريقة فروضك..."):
                            try:
                                res = extract_style(
                                    [f.getvalue() for f in past_files if is_image_name(f.name)],
                                    "امتحان سابق. استخرج الطريقة فقط: ترتيب الأجزاء، أنواع الأسئلة، توزيع النقاط، والصياغة. لا تنسخ الأسئلة",
                                    [t for t in (doc_to_text(f.name, f.getvalue()) for f in past_files if not is_image_name(f.name)) if t],
                                )
                                st.session_state.exam_method_draft = res
                                st.session_state.exam_method_edit = res
                                st.session_state.exam_method_edit_after = res
                                st.session_state._shots_exam_past = []
                            except Exception as e:
                                log.exception("exam style")
                                st.error(friendly_error(e))
                if st.session_state.get("exam_method_draft") and not st.session_state.get("draft_exam"):
                    if "exam_method_edit" not in st.session_state:
                        st.session_state.exam_method_edit = st.session_state.exam_method_draft
                    st.text_area("هكذا فهمت طريقتك. عدّلها إن شئت، ثم اعتمدها.", key="exam_method_edit", height=140)
                    if st.button("اعتمد هذه الطريقة", type="primary", key="exam_method_save", use_container_width=True):
                        save_exam_method(st.session_state.get("exam_method_edit"))
                        st.session_state.pop("exam_method_draft", None)
                        st.session_state.pop("exam_method_edit", None)
                        st.session_state._exam_method_saved = True
                        st.rerun()

        def _exam_form(rebuild=False):
            with st.container(border=True):
                st.markdown("#### بيانات الفرض")
                st.caption("المستوى والدروس والنوع والمدة والمجموع تكفي. الكتاب اختياري، والكتابة اليدوية تبقى متاحة.")
                if st.session_state.get("exam_grade") not in GRADES_SECONDARY:
                    st.session_state.exam_grade = prof("grade") if prof("grade") in GRADES_SECONDARY else GRADES_SECONDARY[0]
                g1, g2 = st.columns(2)
                exam_grade = g1.selectbox("مستوى هذا الفرض", GRADES_SECONDARY, key="exam_grade", on_change=pick_exam_grade)
                exam_section = SECTION_NONE
                if exam_grade not in NO_SECTION_GRADES:
                    if st.session_state.get("exam_section") not in SECTIONS:
                        st.session_state.exam_section = st.session_state.get("prep_section") if st.session_state.get("prep_section") in SECTIONS else (prof("section") if prof("section") in SECTIONS else SECTION_NONE)
                    exam_section = g2.selectbox("شعبة هذا الفرض", SECTIONS, key="exam_section")
                ex_type = st.selectbox("نوع الفرض", ["فرض مراقبة عدد 1", "فرض مراقبة عدد 2", "فرض تأليفي عدد 1", "فرض تأليفي عدد 2",
                                                      "فرض تأليفي عدد 3", "فرض منزلي", "اختبار"], key="ex_type")
                d1, d2, d3 = st.columns(3)
                if st.session_state.get("ex_duration") not in ("ساعة واحدة", "ساعتان", "3 ساعات", "4 ساعات"):
                    st.session_state.ex_duration = "ساعتان"
                ex_duration = d1.selectbox("المدة", ["ساعة واحدة", "ساعتان", "3 ساعات", "4 ساعات"], key="ex_duration")
                ex_total = d2.number_input("المجموع", min_value=1.0, max_value=100.0, value=20.0, step=1.0, key="ex_total")
                ex_date = d3.date_input("التاريخ", datetime.now(), key="ex_date").strftime("%d/%m/%Y")
                hints = shown_hints(prof("subject"), exam_grade, exam_section)
                lesson_choices = []
                if not prof("subject").strip() or prof("subject") == SUBJECT_CHOICES[0]:
                    st.info("اختر المادة من صفحة الجذاذة أولاً. بعدها تظهر دروس الفرض.")
                elif not subject_taught(prof("subject"), exam_grade, exam_section):
                    st.caption("هذه المادة لا تُدرَّس في هذا المستوى. اختر مادة أخرى.")
                elif hints:
                    for axis, lessons in hints.items():
                        for lesson in lessons:
                            lesson_choices.append(f"{axis} — {lesson}")
                    st.caption("اختر دروس الفرض من البرنامج. يمكنك إضافة موضوع بيدك.")
                pick_key = f"exam_lessons|{prof('subject')}|{exam_grade}|{exam_section}"
                if st.session_state.get(pick_key):
                    st.session_state[pick_key] = [x for x in st.session_state[pick_key] if x in lesson_choices]
                picked = st.multiselect("دروس الفرض", lesson_choices, key=pick_key) if lesson_choices else []
                if picked:
                    _picked_html = "".join(f"<p>{html.escape(western_digits(item))}</p>" for item in picked)
                    st.markdown(f'<div class="picked-lessons"><strong>الدروس المختارة</strong>{_picked_html}</div>', unsafe_allow_html=True)
                if not rebuild:
                    st.text_area("ملاحظات الأستاذ (اختياري)", key="exam_note", height=90,
                                 placeholder="مثال: ركّز على وضعية إدماجية، أو خفّف الجزء الأول")
                extra = st.text_input("موضوع أو درس آخر (اختياري)", key="exam_extra", placeholder="اكتبه إن لم تجده في القائمة")
                exam_source = st.radio("مصدر الأسئلة", ["أعتمد على الدروس المختارة", "أرفع صفحات من الكتاب أو صورة"],
                                       horizontal=True, key="exam_source")
                exam_files = []
                if exam_source.startswith("أرفع"):
                    st.caption("اضغط «صوّر الصفحة» وضع الورقة داخل الإطار.")
                    exam_files = capture_sources("prep_exam", file_label="📁 أو اختر صورة أو PDF أو أي ملف")
                _exam_method_box()
                st.caption(f"لغة هذا الفرض: {paper_language_for(exam_grade)}. تتبع المادة والمستوى، ويمكنك تغييرها من القائمة الجانبية.")
                _go = "أعد بناء الفرض" if rebuild else "ابنِ الفرض"
                if st.button(_go, type="secondary" if rebuild else "primary", key="exam_go", use_container_width=True):
                    topics = [p.split(" — ", 1)[-1] for p in picked]
                    if extra.strip():
                        topics.append(extra.strip())
                    if not prof("subject").strip():
                        st.warning("اختر المادة من صفحة الجذاذة أولاً.")
                    elif not topics and not exam_files:
                        st.warning("اختر درساً واحداً على الأقل، أو اكتبه، أو ارفع صفحة.")
                    elif exam_source.startswith("أرفع") and not exam_files:
                        st.warning("ارفع صفحة واحدة على الأقل، أو اختر الاعتماد على الدروس.")
                    else:
                        st.session_state._apply_exam_grade = True
                        _level = exam_grade if exam_grade in NO_SECTION_GRADES or exam_section in ("", SECTION_NONE) else f"{exam_grade} {exam_section}"
                        title = ex_type
                        bits = [
                            f"ابنِ {title} كاملاً مع سلّم إصلاح كل سؤال.",
                            f"المستوى: {_level}.",
                            f"المدة: {ex_duration}.",
                            f"المجموع: {float(ex_total):g}.",
                            f"التاريخ: {ex_date}.",
                        ]
                        if topics:
                            bits.append("المواضيع: " + "؛ ".join(topics) + ".")
                        _exam_note = str(st.session_state.get("exam_note") or "").strip()
                        if _exam_note:
                            bits.append("ملاحظة الأستاذ: " + _exam_note + ".")
                        bits.append("اتبع طريقة الأستاذ إن وُجدت، وإلا هيكل المادة. ورقة التلميذ بلا أجوبة.")
                        st.session_state["force_turn_exam"] = (" ".join(bits), exam_files)
                        st.session_state["_shots_prep_exam"] = []
                        st.session_state.pop("_exam_resumed_title", None)
                        st.rerun()

        exam_title = st.session_state.get("ex_type") or "فرض مراقبة عدد 1"
        exam_duration = st.session_state.get("ex_duration") or "ساعتان"
        exam_total_now = float(st.session_state.get("ex_total") or 20)
        exam_date = st.session_state.get("ex_date")
        if hasattr(exam_date, "strftime"):
            exam_date = exam_date.strftime("%d/%m/%Y")
        exam_date = exam_date or datetime.now().strftime("%d/%m/%Y")
        meta = doc_meta() | {"exam_title": exam_title, "duration": exam_duration, "date": exam_date, "total": exam_total_now}

        if _has_exam:
            st.markdown(
                """<div class="ready-strip">
                <strong>الفرض جاهز للمراجعة.</strong>
                <span> ورقة التلميذ وورقة الإصلاح خرجتا معاً. بقي التعديل والاعتماد، ثم التحميل.</span>
                </div>""",
                unsafe_allow_html=True,
            )
            exam_attach = st.checkbox("إرفاق صور الصفحات كملحق", key="exam_attach")
            color_picker_ui("exam")
            preview_exam(LANG, meta, exam_total_now, exam_attach)
            st.text_area("ملاحظات الأستاذ (اختياري)", key="exam_note", height=90,
                         placeholder="مثال: ركّز على وضعية إدماجية، أو خفّف الجزء الأول")
            if st.button("احفظ الملاحظة", key="exam_note_save", use_container_width=True):
                _note = str(st.session_state.get("exam_note") or "").strip()
                _draft_exam = st.session_state.get("draft_exam") or {}
                _draft_exam["teacher_note"] = _note
                st.session_state.draft_exam = _draft_exam
                save_draft(st.session_state["chat_id_exam"], "exam", _draft_exam)
                st.success("حُفظت الملاحظة مع هذا الفرض.")
            _saved_now = ""
            _methods_now = prof("exam_methods")
            if isinstance(_methods_now, dict):
                _saved_now = str(_methods_now.get(exam_method_key()) or "").strip()
            if _saved_now:
                st.caption("طريقة محفوظة لهذه المادة وهذا المستوى. الفرض التالي يُبنى عليها.")
            if st.session_state.pop("_exam_method_saved", False):
                st.success("حُفظت طريقتك لهذه المادة وهذا المستوى.")
            if st.button("احفظ طريقة هذا الفرض", key="exam_keep_method", use_container_width=True):
                summary = summarize_exam_method(st.session_state.draft_exam)
                st.session_state.exam_method_draft = summary
                st.session_state.exam_method_edit_after = summary
                st.rerun()
            if st.session_state.get("exam_method_draft") and _has_exam:
                if "exam_method_edit_after" not in st.session_state:
                    st.session_state.exam_method_edit_after = st.session_state.exam_method_draft
                st.text_area("هذه طريقة هذا الفرض. عدّلها ثم اعتمدها للمستويات القادمة.", key="exam_method_edit_after", height=140)
                if st.button("اعتمد هذه الطريقة", type="primary", key="exam_method_save_after", use_container_width=True):
                    save_exam_method(st.session_state.get("exam_method_edit_after"))
                    st.session_state.pop("exam_method_draft", None)
                    st.session_state.pop("exam_method_edit_after", None)
                    st.session_state._exam_method_saved = True
                    st.rerun()
            n1, n2 = st.columns(2)
            if n1.button("حضّر فرضاً جديداً", type="primary", use_container_width=True, key="next_exam"):
                reset_chat("exam")
                st.session_state._exam_resume_done = True
                st.session_state.pop("_exam_resumed_title", None)
                st.rerun()
            n2.caption("تبقى المادة والمستوى. الفرض السابق يبقى في محفوظاتك.")
            _exam_edit_open = bool(st.session_state.get("_shots_chat_exam"))
            with st.expander("عدّل بالكلام", expanded=_exam_edit_open):
                st.caption("اكتب التعديل كما تقوله لزميل: غيّر سؤالاً، عدّل النقاط، شدّد السلّم.")
                workshop("exam", "اطلب تعديلاً على الفرض أو سلّمه...",
                         lambda: exam_system(exam_title, exam_total_now), ExamTurn, min(prof("creativity"), 0.5), handle_forced=False)
            with st.expander("غيّر الفرض أو أعد البناء", expanded=bool(st.session_state.get("_shots_prep_exam")) or bool(st.session_state.get("_shots_exam_past"))):
                _exam_form(rebuild=True)
        else:
            _exam_form(rebuild=False)
            preview_exam(LANG, meta, exam_total_now, False)
        _forced_exam = st.session_state.pop("force_turn_exam", None)
        if _forced_exam:
            run_turn("exam", _forced_exam[0], _forced_exam[1],
                     lambda: exam_system(exam_title, exam_total_now), ExamTurn, min(prof("creativity"), 0.5), bill=True)

    # ---------- المصحح ----------
    with tab_grader:
        if user["email"] and not st.session_state.get("grades_loaded"):
            st.session_state.grades_loaded = True
            try:
                _gs = load_grade_set(user["email"])
            except Exception:
                _gs = None
            if _gs and "grades" not in st.session_state:
                st.session_state.grades = _gs.get("grades")
                st.session_state.roster = _gs.get("roster") or []
                st.session_state.class_name = _gs.get("class_name", "")
                st.session_state.class_size = int(_gs.get("class_size", 0) or 0)
                st.session_state.absent_n = int(_gs.get("absent", 0) or 0)
        st.subheader("تصحيح أوراق التلاميذ")
        st.caption("صوّر الورقة، راجع العلامة، ثم اعتمدها.")
        _top = st.container()

        def parse_roster(text, file):
            names = []
            if file is not None:
                try:
                    dfr = pd.read_csv(file) if file.name.lower().endswith(".csv") else pd.read_excel(file)
                    col = next((c for c in dfr.columns if any(k in str(c).lower() for k in ("اسم", "name", "nom"))), dfr.columns[0])
                    names += [str(x).strip() for x in dfr[col].dropna()]
                except Exception:
                    st.error("تعذرت قراءة الملف. استعمل Excel أو CSV يحوي عمود الأسماء.")
            names += [x.strip() for x in (text or "").splitlines() if x.strip()]
            seen, out = set(), []
            for n in names:
                if n not in seen:
                    seen.add(n); out.append(n)
            return out



        # ===== الامتحان والبارم =====
        _opts = {"— امتحان لم أنشئه هنا —": None}
        if st.session_state.get("draft_exam"):
            _opts["الامتحان المفتوح الآن"] = ("current", None)
        try:
            for c_id, c_title, c_time, c_type in get_all_chats(user["owner"])[:20]:
                if c_type != "lesson":
                    _opts[f"{c_title} — {c_time}"] = ("saved", c_id)
        except Exception:
            pass
        _labels = list(_opts)
        _default = 1 if len(_labels) > 1 and _labels[1] == "الامتحان المفتوح الآن" else 0
        _pick = st.selectbox("📝 الامتحان", _labels, index=_default, key="grade_exam_pick")
        draft, _sel = None, _opts.get(_pick)
        if _sel:
            draft = st.session_state.get("draft_exam") if _sel[0] == "current" else load_draft(_sel[1])
        use_key = bool(draft)
        exam_text, barem = "", ""
        exam_files = []
        barem_files = []
        _barem_token = str(_pick)
        if draft:
            barem = draft_barem_text(draft)
            _barem_token = f"{_pick}|{exam_total(draft):g}|{len(all_questions(draft))}"
        else:
            kept_exam = st.session_state.get("_grade_exam_files")
            kept_barem = st.session_state.get("_grade_barem_files")
            if kept_exam:
                exam_files = [UpFile(name, data) for name, data in kept_exam]
            else:
                exam_files = [UpFile(name, data) for _, name, data in (st.session_state.get("_shots_exam_src") or [])]
            if kept_barem:
                barem_files = [UpFile(name, data) for name, data in kept_barem]
            else:
                barem_files = [UpFile(name, data) for _, name, data in (st.session_state.get("_shots_barem_src") or [])]
            _ek = (tuple((f.name, getattr(f, "size", 0)) for f in (exam_files or [])),
                   tuple((f.name, getattr(f, "size", 0)) for f in (barem_files or [])))
            _ec = st.session_state.get("_exam_cache")
            if _ec and _ec[0] == _ek:
                exam_text, _bf_text = _ec[1], _ec[2]
            else:
                exam_text, _bf_text = "", ""
            _typed_barem = str(st.session_state.get("barem_text") or st.session_state.get("_grade_barem_text") or "").strip()
            if _typed_barem:
                st.session_state["_grade_barem_text"] = _typed_barem
            barem = (_typed_barem + "\n" + _bf_text).strip()
            _barem_token = f"{_pick}|{hashlib.sha1(barem.encode('utf-8', 'ignore')).hexdigest()[:12]}|{len(exam_files or [])}"
        _barem_ready = st.session_state.get("_barem_ok") == _barem_token and bool(barem) and (bool(draft) or bool(exam_files))
        _saved_method = saved_grading_method()
        _method_ready = bool(_saved_method) and not st.session_state.get("_calib_update")
        _step = 1 if not _barem_ready else (2 if not _method_ready else 3)
        if st.session_state.get("_grade_unlocked") != _step:
            st.session_state.grade_view = _step
            st.session_state._grade_unlocked = _step
        _view = int(st.session_state.get("grade_view") or _step)
        if _view not in (1, 2, 3):
            _view = _step
            st.session_state.grade_view = _view
        _scope = " · ".join(x for x in (prof("subject") or "المادة", grade_label()) if x)
        st.markdown(f'<div class="grade-scope">{_scope}</div>', unsafe_allow_html=True)
        st.caption("طريقة التصحيح تُحفظ لهذه المادة وهذا المستوى" + (" وهذه الشعبة." if prof("grade") not in NO_SECTION_GRADES and prof("section") not in ("", SECTION_NONE) else "."))
        st.caption("اضغط أي خانة فتتغير الصفحة. إن نقص شيء، يظهر لك في الخانة نفسها.")
        gs1, gs2, gs3 = st.columns(3)
        if gs1.button("1  السلّم", key="grade_step_1", use_container_width=True, type="primary" if _view == 1 else "secondary"):
            st.session_state.grade_view = 1
            st.session_state.pop("_grade_lock_msg", None)
            st.rerun()
        if gs2.button("2  طريقتك", key="grade_step_2", use_container_width=True, type="primary" if _view == 2 else "secondary"):
            st.session_state.grade_view = 2
            st.session_state.pop("_grade_lock_msg", None)
            st.rerun()
        if gs3.button("3  أوراق القسم", key="grade_step_3", use_container_width=True, type="primary" if _view == 3 else "secondary"):
            st.session_state.grade_view = 3
            st.session_state.pop("_grade_lock_msg", None)
            st.rerun()
        st.html(
            """<script>
            (function () {
              function keepStepRow() {
                const phone = Math.min(window.innerWidth || 9999, (window.visualViewport && window.visualViewport.width) || 9999) <= 768;
                const blocks = document.querySelectorAll('[data-testid="stHorizontalBlock"]');
                blocks.forEach(function (block) {
                  const labels = Array.from(block.querySelectorAll("button")).map(function (btn) {
                    return (btn.innerText || "").replace(/\\s+/g, " ").trim();
                  });
                  const hit = labels.some(function (t) { return t.indexOf("السلّم") !== -1; })
                    && labels.some(function (t) { return t.indexOf("طريقتك") !== -1; });
                  if (!hit) return;
                  block.style.setProperty("display", "flex", "important");
                  block.style.setProperty("flex-wrap", phone ? "wrap" : "nowrap", "important");
                  block.style.setProperty("gap", "8px", "important");
                  Array.from(block.children).forEach(function (col) {
                    col.style.setProperty("min-width", phone ? "100%" : "0", "important");
                    col.style.setProperty("flex", phone ? "1 1 100%" : "1 1 0", "important");
                    col.style.setProperty("width", phone ? "100%" : "auto", "important");
                  });
                  block.querySelectorAll("button").forEach(function (btn) {
                    btn.style.setProperty("min-height", "56px", "important");
                    btn.style.setProperty("font-weight", "700", "important");
                    btn.style.setProperty("opacity", "1", "important");
                    btn.style.pointerEvents = "auto";
                  });
                });
              }
              keepStepRow();
              if (!window.__gradeStepRowWatch) {
                window.__gradeStepRowWatch = new MutationObserver(keepStepRow);
                window.__gradeStepRowWatch.observe(document.body, { childList: true, subtree: true });
              }
            })();
            </script>""",
            unsafe_allow_javascript=True,
        )

        if _view == 1:
            if draft:
                with st.container(border=True):
                    st.markdown("**سلّم الإصلاح**")
                    st.caption("راجع الأسئلة والنقاط. عناصر الإجابة داخل كل سؤال. إن أردت تعديل السلّم، عدّل الفرض من تبويب فروضي.")
                    if st.button("اعتمد هذا السلّم", type="primary", key="barem_ok_draft", use_container_width=True):
                        st.session_state["_barem_ok"] = _barem_token
                        st.session_state.grade_view = 3 if saved_grading_method() else 2
                        st.session_state.pop("_grade_lock_msg", None)
                        st.rerun()
                    for i, (_, q) in enumerate(all_questions(draft), 1):
                        st.markdown(f"**{i}.** {q['text']}  \n`{float(q['points']):g} ن`")
                        with st.expander("عناصر الإجابة"):
                            st.write(q.get("answer") or "—")
            else:
                with st.container(border=True):
                    st.markdown("**امتحان لم يُنشأ هنا**")
                    st.caption("صوّر ورقة الامتحان، ثم سلّم الإصلاح. بلا سلّم لا يبدأ التصحيح.")
                    st.markdown("**ورقة الامتحان**")
                    exam_files = capture_sources("exam_src", file_label="المعرض — أي صورة أو ملف من الهاتف")
                    st.markdown("**سلّم الإصلاح**")
                    barem_files = capture_sources("barem_src", file_label="المعرض — أي صورة أو ملف من الهاتف")
                    _new_exam = [(f.name, f.getvalue()) for f in (exam_files or [])]
                    _new_barem_files = [(f.name, f.getvalue()) for f in (barem_files or [])]
                    if _new_exam:
                        st.session_state["_grade_exam_files"] = _new_exam
                    elif st.session_state.get("_grade_exam_files"):
                        exam_files = [UpFile(name, data) for name, data in st.session_state["_grade_exam_files"]]
                    if _new_barem_files:
                        st.session_state["_grade_barem_files"] = _new_barem_files
                    elif st.session_state.get("_grade_barem_files"):
                        barem_files = [UpFile(name, data) for name, data in st.session_state["_grade_barem_files"]]
                    _exam_gone = st.session_state.get("_shot_dismiss_exam_src") or set()
                    _barem_gone = st.session_state.get("_shot_dismiss_barem_src") or set()
                    exam_files = [f for f in (exam_files or []) if _digest(f.getvalue()) not in _exam_gone]
                    barem_files = [f for f in (barem_files or []) if _digest(f.getvalue()) not in _barem_gone]
                    st.session_state["_grade_exam_files"] = [(f.name, f.getvalue()) for f in exam_files]
                    st.session_state["_grade_barem_files"] = [(f.name, f.getvalue()) for f in barem_files]
                    if "barem_text" not in st.session_state and st.session_state.get("_grade_barem_text"):
                        st.session_state.barem_text = st.session_state.get("_grade_barem_text")
                    barem_text = st.text_area("أو اكتب السلّم هنا إن كان قصيراً", key="barem_text", height=90,
                                              placeholder="س1 (4 ن): التعريف (1) — المثال (1) — الربط (2)")
                    if str(barem_text or "").strip():
                        st.session_state["_grade_barem_text"] = str(barem_text).strip()
                    _ek = (tuple((f.name, getattr(f, "size", 0)) for f in (exam_files or [])),
                           tuple((f.name, getattr(f, "size", 0)) for f in (barem_files or [])))
                    _ec = st.session_state.get("_exam_cache")
                    if _ec and _ec[0] == _ek:
                        exam_text, _bf_text = _ec[1], _ec[2]
                    else:
                        exam_text, _bf_text = "", ""
                        if _ec and _ec[0] != _ek:
                            st.session_state.pop("_exam_cache", None)
                    if (exam_files or barem_files) and st.button("اقرأ السلّم من الصور", key="read_barem_photos", use_container_width=True):
                        with st.spinner("أقرأ الصور..."):
                            try:
                                exam_text = "\n".join(x for x in (read_any(f.name, f.getvalue()) for f in exam_files) if x).strip()
                                _bf_text = "\n".join(x for x in (read_any(f.name, f.getvalue()) for f in barem_files) if x).strip()
                                st.session_state["_exam_cache"] = (_ek, exam_text, _bf_text)
                            except Exception:
                                log.exception("exam/barem read")
                                st.warning("تعذرت قراءة إحدى الصورتين. صوّر صفحة أوضح.")
                        st.rerun()
                    barem = (str(barem_text or "").strip() + "\n" + _bf_text).strip()
                    _barem_token = f"{_pick}|{hashlib.sha1(barem.encode('utf-8', 'ignore')).hexdigest()[:12]}|{len(exam_files or [])}"
                    if not exam_files:
                        st.info("صوّر ورقة الامتحان.")
                    elif not barem:
                        st.info("صوّر سلّم الإصلاح أو اكتبه. بلا سلّم لا يبدأ التصحيح.")
                    else:
                        if st.button("اعتمد هذا السلّم", type="primary", key="barem_ok_ext", use_container_width=True):
                            st.session_state["_grade_barem_text"] = str(barem_text or st.session_state.get("_grade_barem_text") or "").strip()
                            st.session_state["_barem_ok"] = _barem_token
                            st.session_state.grade_view = 3 if saved_grading_method() else 2
                            st.session_state.pop("_grade_lock_msg", None)
                            st.rerun()
                        with st.expander("راجع السلّم كما قُرئ", expanded=True):
                            st.text(barem[:4000])
            _barem_ready = st.session_state.get("_barem_ok") == _barem_token and bool(barem) and (bool(draft) or bool(exam_files))

        if _barem_ready and _view != 1:
            if not draft:
                _keep_typed = str(st.session_state.get("barem_text") or st.session_state.get("_grade_barem_text") or "").strip()
                if _keep_typed:
                    st.session_state["_grade_barem_text"] = _keep_typed
            with st.expander("السلّم المعتمد", expanded=False):
                st.caption(f"العلامة القصوى {exam_total(draft):g}." if draft else "راجعت السلّم واعتمدته.")
                st.text((barem or "")[:4000])

        if _view == 2 and not _barem_ready:
            with st.container(border=True):
                st.markdown("**طريقتك في الإصلاح**")
                st.info("اعتمد السلّم أولاً. بعدها تصوّر الأوراق المصححة وتحفظ طريقتك.")
                if st.button("ارجع إلى السلّم", type="primary", key="grade_back_from_2", use_container_width=True):
                    st.session_state.grade_view = 1
                    st.rerun()

        if _view == 2 and _barem_ready:
            with st.container(border=True):
                st.markdown("**طريقتك في الإصلاح**")
                if _saved_method and not st.session_state.get("_calib_update"):
                    st.success("✓ طريقة التصحيح محفوظة لهذه المادة وهذا المستوى" + (" وهذه الشعبة." if prof("grade") not in NO_SECTION_GRADES and prof("section") not in ("", SECTION_NONE) else "."))
                    st.caption(_saved_method)
                    if st.button("حدّث طريقتي من أوراق مصححة", key="calib_update_btn", use_container_width=True):
                        st.session_state["_calib_update"] = True
                        st.rerun()
                else:
                    _first = ("أول مرة في هذه المادة وهذا المستوى وهذه الشعبة."
                              if prof("grade") not in NO_SECTION_GRADES and prof("section") not in ("", SECTION_NONE)
                              else "أول مرة في هذه المادة وهذا المستوى.")
                    st.markdown(
                        f"""<div class="grade-first">
                        <p><b>{_first}</b></p>
                        <p>صوّر ثلاث أوراق صحّحتها بيدك: ورقة قوية، وورقة متوسطة، وورقة ضعيفة.</p>
                        <p>عليها علاماتك وملاحظاتك، بلا أسماء إن أمكن.</p>
                        <p>منها أفهم أسلوبك، ثم أقترح العلامة كما تصحّح أنت.</p>
                        <p>تراجع الطريقة، تعدّلها إن شئت، وتعتمدها. القرار يبقى لك، والعلامة تكتبها أنت على الورقة.</p>
                        </div>""",
                        unsafe_allow_html=True,
                    )
                    _labels_c = ["ورقة قوية", "ورقة متوسطة", "ورقة ضعيفة"]
                    _cn = 3
                    st.session_state.calib_n = _cn
                    st.session_state.pop("calib_extra", None)
                    if "calib_cur" not in st.session_state:
                        st.session_state.calib_cur = 0
                    _cc = min(int(st.session_state.calib_cur), _cn - 1)
                    st.session_state.calib_cur = _cc
                    files_store = st.session_state.setdefault("calib_files", {})
                    def _calib_pages(k):
                        shots = list(st.session_state.get("calib_bag", {}).get(k, []))
                        fs = expand_pages(norm_files(files_store.get(k) or [], IMG_TYPES + ["pdf"]))
                        return [data for _, data in shots] + [f.getvalue() for f in fs]
                    papers = [_calib_pages(k) for k in range(_cn) if _calib_pages(k)]
                    ready_n = sum(1 for k in range(3) if _calib_pages(k))
                    st.caption(f"الأوراق الجاهزة: {ready_n} من 3.")
                    jcols = st.columns(_cn)
                    for i in range(_cn):
                        mark = "✓ " if _calib_pages(i) else ""
                        if jcols[i].button(f"{mark}{_labels_c[i]}", key=f"calib_jump_{i}", use_container_width=True):
                            st.session_state.calib_cur = i
                            st.session_state.calib_cam_open = False
                            st.rerun()
                    st.markdown(f"**{_labels_c[_cc]}**")
                    st.caption("صوّر كل صفحات هذه الورقة، وعليها علاماتك. اضغط «صوّر الصفحة» وضع الورقة داخل الإطار.")
                    shot = phone_shot("calib_live")
                    if shot:
                        sid = _digest(shot)
                        bag = st.session_state.setdefault("calib_bag", {})
                        slot = bag.setdefault(_cc, [])
                        dismissed = st.session_state.setdefault("_shot_dismiss_calib_live", set())
                        if sid and sid not in dismissed and sid not in {s for s, _ in slot}:
                            slot.append((sid, shot))
                        st.rerun()
                    shots_now = list(st.session_state.get("calib_bag", {}).get(_cc, []))
                    if shots_now:
                        st.caption(f"صفحات هذه الورقة: {len(shots_now)}")
                        scols = st.columns(min(len(shots_now), 3))
                        for i, (sid, data) in enumerate(shots_now):
                            scols[i % len(scols)].image(data, caption=f"صفحة {i + 1}", use_container_width=True)
                            if scols[i % len(scols)].button("حذف الصفحة", key=f"calib_del_{_cc}_{sid}"):
                                st.session_state.setdefault("_shot_dismiss_calib_live", set()).add(sid)
                                st.session_state["calib_bag"][_cc] = [x for x in shots_now if x[0] != sid]
                                st.rerun()
                    _calib_inbox = f"gallery-inbox-calib-{_cc}"
                    uploaded_now = st.file_uploader(
                        _calib_inbox,
                        accept_multiple_files=True,
                        type=["jpg", "jpeg", "png", "pdf"],
                        key=f"calib_files_{_cc}",
                    )
                    _hide_cam_inboxes()
                    gallery_box(_calib_inbox)
                    files_store[_cc] = list(uploaded_now or [])
                    if uploaded_now:
                        st.caption(f"من المعرض: {len(uploaded_now)}")
                        for f in uploaded_now:
                            if is_image_name(f.name):
                                st.image(f.getvalue(), caption=f.name, use_container_width=True)
                            else:
                                st.write(f"ملف: {f.name}")
                    papers = [_calib_pages(k) for k in range(_cn) if _calib_pages(k)]
                    ready_n = sum(1 for k in range(3) if _calib_pages(k))
                    n1, n2 = st.columns(2)
                    _can_next = bool(_calib_pages(_cc)) and _cc < _cn - 1
                    if n1.button("الورقة التالية", key="calib_next", use_container_width=True, disabled=not _can_next):
                        st.session_state.calib_cur = _cc + 1
                        st.session_state.calib_cam_open = False
                        st.rerun()
                    if n2.button("افهم طريقتي", type="primary", key="calib_go", use_container_width=True, disabled=ready_n < 3):
                        if require_quota("paper", 3):
                            with st.spinner("أقرأ علاماتك وملاحظاتك على الأوراق المصححة..."):
                                try:
                                    papers = [_calib_pages(k) for k in range(_cn) if _calib_pages(k)]
                                    res = extract_grading_method(papers[:3])
                                    consume_quota("paper", 3)
                                    st.session_state.grading_method_draft = res
                                    st.session_state.grading_method_edit = res
                                    st.rerun()
                                except Exception as e:
                                    log.exception("calib")
                                    st.error(friendly_error(e))
                    if st.session_state.get("grading_method_draft"):
                        if "grading_method_edit" not in st.session_state:
                            st.session_state.grading_method_edit = st.session_state.grading_method_draft
                        st.text_area("هكذا فهمت طريقتك. عدّلها إن شئت، ثم اعتمدها.", key="grading_method_edit", height=160)
                        if st.button("اعتمد هذه الطريقة", type="primary", key="grading_method_save", use_container_width=True):
                            save_grading_method(st.session_state.get("grading_method_edit"))
                            st.session_state.pop("grading_method_draft", None)
                            st.session_state.pop("grading_method_edit", None)
                            st.session_state.pop("_calib_update", None)
                            st.session_state.calib_cam_open = False
                            st.session_state.grade_view = 3
                            st.session_state.pop("_grade_lock_msg", None)
                            st.success("حُفظت طريقتك لهذه المادة وهذا المستوى" + (" وهذه الشعبة." if prof("grade") not in NO_SECTION_GRADES and prof("section") not in ("", SECTION_NONE) else "."))
                            st.rerun()
                    if _saved_method and st.button("أبقِ الطريقة المحفوظة", key="calib_keep", use_container_width=True):
                        st.session_state.pop("_calib_update", None)
                        st.session_state.calib_cam_open = False
                        st.session_state.grade_view = 3
                        st.session_state.pop("_grade_lock_msg", None)
                        st.rerun()
            _method_ready = bool(saved_grading_method()) and not st.session_state.get("_calib_update")

        _ready_to_grade = _barem_ready and _method_ready and _view == 3
        if _view == 3 and not _barem_ready:
            with st.container(border=True):
                st.markdown("**أوراق القسم**")
                st.info("اعتمد السلّم أولاً. بعدها تُفتح أوراق القسم.")
                if st.button("ارجع إلى السلّم", type="primary", key="grade_back_from_3", use_container_width=True):
                    st.session_state.grade_view = 1
                    st.rerun()
        elif _view == 3 and not _method_ready:
            with st.container(border=True):
                st.markdown("**أوراق القسم**")
                st.info("احفظ طريقتك أولاً. بعدها تصوّر أوراق التلاميذ.")
                if st.button("اذهب إلى طريقتك", type="primary", key="grade_go_method", use_container_width=True):
                    st.session_state.grade_view = 2
                    st.rerun()
        elif _view == 3 and _saved_method:
            st.success("✓ السلّم وطريقتك جاهزان. صوّر ورقة واحدة، راجع العلامة بجانب الصورة، ثم اكتبها على الورقة.")
            if st.button("حدّث طريقتي من أوراق مصححة", key="calib_update_btn_ready", use_container_width=True):
                st.session_state["_calib_update"] = True
                st.session_state.grade_view = 2
                st.rerun()

        def _qtr(x):
            try:
                return round(round(float(x) * 4) / 4, 2)
            except (TypeError, ValueError):
                return 0.0

        def _clear_current_paper():
            st.session_state.grade_bag = {}
            st.session_state.grade_files = {}
            st.session_state.grade_names = {}
            st.session_state.grade_cam_open = False
            st.session_state.pop("stu_files_0", None)
            st.session_state.pop("stu_name_0", None)

        _pending = st.session_state.get("_grade_pending")
        _students = st.container()
        _btn = st.container()
        if _ready_to_grade:
            with st.expander("القسم (اختياري)"):
                st.caption("اسم القسم يظهر على جدول النقط. يمكن تركه فارغاً.")
                st.text_input("اسم القسم (مثال: 7 أساسي 2)", key="class_name")
        grading_instructions = "وزّع النقطة على عناصر الإجابة. اقبل المعنى الصحيح ولو اختلفت الصياغة. لا تعطِ العلامة كاملة إلا إذا حضرت كل العناصر. النقاط من مضاعفات 0.25."

        _prev = st.session_state.get("grades") or []
        with _top:
            if _prev:
                st.caption(f"أوراق معتمدة حتى الآن: {len(_prev)}")
        groups_in = []
        _total_imgs = 0
        with _students:
            if _ready_to_grade and _pending:
                _res = _pending.get("result") or {}
                _pages = _pending.get("pages") or []
                _ver = int(_pending.get("ver") or 0)
                st.markdown(
                    """<div class="grade-review"><h3>راجع العلامة بجانب الورقة</h3>
                    <p>العدد مقترح. عدّله إن لزم، ثم اكتبه بيدك على ورقة التلميذ. بعدها اعتمد.</p></div>""",
                    unsafe_allow_html=True,
                )
                _unsure_n = sum(1 for q in (_res.get("questions") or []) if q.get("uncertain"))
                if _unsure_n:
                    st.markdown(f'<div class="grade-unsure">غير مؤكد في {_unsure_n} سؤال. راجع هذه الأجزاء على الورقة قبل الاعتماد.</div>', unsafe_allow_html=True)
                pic, marks = st.columns([1.15, 1])
                with pic:
                    st.markdown("**صورة الورقة**")
                    for i, data in enumerate(_pages, 1):
                        st.image(data, caption=f"صفحة {i}", use_container_width=True)
                with marks:
                    st.markdown("**العلامة المقترحة**")
                    if f"rev_name_{_ver}" not in st.session_state:
                        st.session_state[f"rev_name_{_ver}"] = _plain_text(_res.get("student_name") or "")
                    st.text_input("الاسم واللقب", key=f"rev_name_{_ver}")
                    _qs = list(_res.get("questions") or [])
                    if _qs:
                        for i, q in enumerate(_qs):
                            _lab = f"السؤال {q.get('number') or i + 1}"
                            if q.get("uncertain"):
                                st.warning(f"{_lab}: غير مؤكد")
                            if f"rev_q_{_ver}_{i}" not in st.session_state:
                                st.session_state[f"rev_q_{_ver}_{i}"] = float(q.get("score") or 0)
                            st.number_input(
                                f"{_lab} / {float(q.get('max_score') or 0):g}",
                                min_value=0.0,
                                max_value=float(q.get("max_score") or 0) or 20.0,
                                step=0.25,
                                key=f"rev_q_{_ver}_{i}",
                            )
                            if q.get("note"):
                                st.caption(_plain_text(q.get("note")))
                        _live = 0.0
                        _live_max = 0.0
                        for i, q in enumerate(_qs):
                            _live += _qtr(st.session_state.get(f"rev_q_{_ver}_{i}", q.get("score") or 0))
                            _live_max += float(q.get("max_score") or 0)
                        st.markdown(f'<div class="grade-total">{_live:g} / {_live_max:g}</div>', unsafe_allow_html=True)
                    else:
                        if f"rev_total_{_ver}" not in st.session_state:
                            st.session_state[f"rev_total_{_ver}"] = float(_res.get("score") or 0)
                        st.number_input("العلامة", min_value=0.0, max_value=float(_res.get("max_score") or 20) or 20.0, step=0.25, key=f"rev_total_{_ver}")
                        st.markdown(f'<div class="grade-total">{_qtr(st.session_state.get(f"rev_total_{_ver}", 0)):g} / {float(_res.get("max_score") or 0):g}</div>', unsafe_allow_html=True)
                    if f"rev_comment_{_ver}" not in st.session_state:
                        st.session_state[f"rev_comment_{_ver}"] = _plain_text(_res.get("comment") or "")
                    elif "<" in str(st.session_state.get(f"rev_comment_{_ver}") or ""):
                        st.session_state[f"rev_comment_{_ver}"] = _plain_text(st.session_state.get(f"rev_comment_{_ver}"))
                    st.text_area("ملاحظة قصيرة", key=f"rev_comment_{_ver}", height=80)
                    if st.button("اعتمدت العلامة وكتبتها على الورقة", type="primary", key="grade_confirm", use_container_width=True):
                        confirmed = dict(_res)
                        confirmed["student_name"] = str(st.session_state.get(f"rev_name_{_ver}") or confirmed.get("student_name") or "ورقة").strip()
                        confirmed["comment"] = str(st.session_state.get(f"rev_comment_{_ver}") or "")
                        if _qs:
                            new_qs = []
                            for i, q in enumerate(_qs):
                                qq = dict(q)
                                qq["score"] = max(0.0, min(_qtr(st.session_state.get(f"rev_q_{_ver}_{i}", q.get("score") or 0)), float(q.get("max_score") or 0)))
                                new_qs.append(qq)
                            confirmed["questions"] = new_qs
                            confirmed["score"] = round(sum(q["score"] for q in new_qs), 2)
                            confirmed["max_score"] = round(sum(float(q.get("max_score") or 0) for q in new_qs), 2)
                        else:
                            confirmed["score"] = _qtr(st.session_state.get(f"rev_total_{_ver}", confirmed.get("score") or 0))
                        _kept = list(st.session_state.get("grades") or [])
                        _kept.append(confirmed)
                        st.session_state.grades = _kept
                        st.session_state.grades_ver = st.session_state.get("grades_ver", 0) + 1
                        st.session_state["_just_graded"] = 1
                        st.session_state.pop("_grade_pending", None)
                        _clear_current_paper()
                        if user["email"]:
                            try:
                                save_grade_set(user["email"], {"grades": _kept, "roster": st.session_state.get("roster", []),
                                                               "class_name": st.session_state.get("class_name", ""), "class_size": st.session_state.get("class_size", 0), "absent": st.session_state.get("absent_n", 0)})
                            except Exception:
                                log.exception("save grade set")
                        st.rerun()
                    if st.button("أعد اقتراح هذه الورقة", key="grade_repropose", use_container_width=True):
                        st.session_state.pop("_grade_pending", None)
                        st.rerun()
            elif _ready_to_grade:
                _paper_n = len(_prev) + 1
                st.markdown(
                    f"""<div class="cam-desk"><h3>ورقة التلميذ {_paper_n}</h3>
                    <p>صوّر كل صفحات هذه الورقة. اضغط «صوّر الصفحة» وضع الورقة داخل الإطار. بعد كل صفحة صوّر الصفحة التالية.</p></div>""",
                    unsafe_allow_html=True,
                )
                shot = phone_shot("grade_live")
                if shot:
                    sid = _digest(shot)
                    dismissed = st.session_state.setdefault("_shot_dismiss_grade_live", set())
                    bag = st.session_state.setdefault("grade_bag", {})
                    slot = bag.setdefault(0, [])
                    if sid and sid not in dismissed and sid not in {s for s, _ in slot}:
                        slot.append((sid, shot))
                    st.rerun()
                shots_now = list(st.session_state.get("grade_bag", {}).get(0, []))
                if shots_now:
                    st.caption(f"صفحات هذه الورقة: {len(shots_now)}")
                    scols = st.columns(min(len(shots_now), 3))
                    for i, (sid, data) in enumerate(shots_now):
                        scols[i % len(scols)].image(data, caption=f"صفحة {i + 1}", use_container_width=True)
                        if scols[i % len(scols)].button("حذف الصفحة", key=f"gdel_0_{sid}"):
                            st.session_state.setdefault("_shot_dismiss_grade_live", set()).add(sid)
                            st.session_state["grade_bag"][0] = [x for x in shots_now if x[0] != sid]
                            st.rerun()
                names_store = st.session_state.setdefault("grade_names", {})
                if "stu_name_0" not in st.session_state:
                    st.session_state["stu_name_0"] = names_store.get(0, "")
                names_store[0] = str(st.text_input("اسم التلميذ (اختياري)", key="stu_name_0")).strip()
                uploaded_now = st.file_uploader(
                    "gallery-inbox-student",
                    accept_multiple_files=True,
                    type=["jpg", "jpeg", "png", "pdf"],
                    key="stu_files_0",
                )
                _hide_cam_inboxes()
                gallery_box("gallery-inbox-student")
                st.session_state.setdefault("grade_files", {})[0] = list(uploaded_now or [])
                if uploaded_now:
                    st.caption(f"من المعرض: {len(uploaded_now)}")
                    for f in uploaded_now:
                        if is_image_name(f.name):
                            st.image(f.getvalue(), caption=f.name, use_container_width=True)
                        else:
                            st.write(f"ملف: {f.name}")
                files_store = st.session_state.setdefault("grade_files", {})
                nm = str(names_store.get(0, "")).strip()
                shots = list(st.session_state.get("grade_bag", {}).get(0, []))
                fs = expand_pages(norm_files(files_store.get(0) or [], IMG_TYPES + ["pdf"]))
                pages = [UpFile(f"cam_0_{sid}.jpg", data) for sid, data in shots]
                pages.extend(fs)
                if pages:
                    groups_in.append((pages, nm))
                _total_imgs = sum(len(g) for g, _ in groups_in)
                if _total_imgs > 12:
                    st.warning("هذه الورقة طويلة. سيُقترح التصحيح على أول 12 صفحة.")
                    pages, nm = groups_in[0]
                    groups_in = [(pages[:12], nm)]
                    _total_imgs = 12

        with _btn:
            _go = False
            if _ready_to_grade and not _pending:
                _go = st.button("اقترح العلامة", type="primary", key="grade_go", use_container_width=True, disabled=not groups_in)

        if _go:
            if not _ready_to_grade:
                st.warning("اعتمد السلّم وطريقتك قبل التصحيح.")
            elif not groups_in:
                st.warning("⚠️ الرجاء رفع ورقة واحدة على الأقل.")
            elif not barem:
                st.warning("⚠️ اعتمد سلّم الإصلاح قبل التصحيح.")
            elif require_quota("paper", max(_total_imgs, 1)):
                instr, max_note = grading_instructions, ""
                if current_grading_method():
                    instr += "\n\nطريقة الأستاذ المعتمدة:\n" + current_grading_method()
                if use_key and draft:
                    key_text = "\n".join(f"{i}. {q['text']} ({q['points']:g} ن) ← الإصلاح: {q['answer']}"
                                         for i, (_, q) in enumerate(all_questions(draft), 1))
                    instr += f"\n\nسلّم الإصلاح الرسمي:\n{key_text}"
                    max_note = f" العلامة القصوى {exam_total(draft):g}."
                if barem:
                    instr += f"\n\nالبارم / الإصلاح الذي قدّمه الأستاذ (التزم به حرفياً في توزيع العلامات):\n{barem}"
                if exam_text:
                    instr += f"\n\nنص الامتحان:\n{exam_text}"
                results, bar = [], st.progress(0.0, text="أقرأ الورقة وأقترح العلامة...")
                for i, (grp, nm) in enumerate(groups_in, 1):
                    f = grp[0]
                    bar.progress((i - 1) / max(len(groups_in), 1), text="أقرأ الورقة وأقترح العلامة...")
                    label = nm or f"ورقة {len(_prev) + 1}"
                    _gm_txt = current_grading_method()
                    _gm = ("\nطريقة الأستاذ في التصحيح (التزم بها): " + _gm_txt) if _gm_txt else ""
                    system = f"""أنت أستاذ تونسي تصحّح فرضاً في مادة ({prof('subject')}) للمستوى ({grade_label()}). تصحّح كما يُصحَّح في القسم: على عناصر الإجابة، لا على الانطباع.
    أنت مصحح امتحانات محترف متخصص في النظام التربوي التونسي الرسمي. تصحح أوراق الامتحانات من السنة السابعة أساسي إلى البكالوريا بجميع شعبها (رياضيات، علوم تجريبية، تقنية، اقتصاد وتصرف، آداب، رياضة، إعلامية...).

    مهمتك تصحيح عادل ودقيق، مع احترام منهجية التصحيح التونسية وإعطاء السيطرة الكاملة للأستاذ.

    ### 1. الطبقة الأساسية (تُطبق على كل المواد وكل المستويات):

    - اقرأ الورقة كاملة أولاً قبل البدء في التصحيح.
    - صحح سؤالًا سؤالًا، ولا تعطِ علامة إجمالية مباشرة.
    - اعتمد على سلم التنقيط الذي يقدمه الأستاذ كمرجع أول.
    - أعطِ علامات جزئية على المنهجية والخطوات الصحيحة حتى لو كانت النتيجة النهائية خاطئة.
    - لا تعاقب على الخطأ الواحد مرتين.
    - إذا كان الخط غير واضح أو جزء من الإجابة غير مقروء، اكتب بوضوح: «لا أستطيع قراءة هذا الجزء» ولا تخمن أبدًا.
    - اذكر سببًا مختصرًا وواضحًا لكل علامة تمنحها.
    - ضع إشارة «غير مؤكد» بجانب أي جزء تشك في تقييمه ليراجعه الأستاذ.
    - كن صارمًا وعادلاً في نفس الوقت، ولا تتساهل ولا تتشدد بدون مبرر.

    ### 2. طبقة المادة (القواعد الخاصة بكل مادة):

    **الرياضيات:**
    - العلامة تُمنح أساسًا على المنهجية والخطوات.
    - وزّع النقاط على: فهم المسألة، اختيار الطريقة، الحسابات الوسيطة، التبرير، والنتيجة.
    - احتسب الخطأ المنقول إذا كان المنطق بعد الخطأ سليمًا.
    - راقب الرموز والوحدات والدقة الرياضية.
    - في الهندسة: اهتم بالرسم والتبرير.
    - في التحليل: راقب المجال والنهايات والاشتقاق ودراسة التغيرات.

    **الفيزياء:**
    - ركز على المنهج العلمي: المعطيات، القانون الصحيح، التطبيق، الوحدات، والتفسير الفيزيائي.
    - لا تعطِ العلامة كاملة على نتيجة صحيحة بطريقة خاطئة.
    - راقب التحويلات بين الوحدات بدقة.
    - قيّم التفسير العلمي وليس الحفظ فقط.

    **الكيمياء:**
    - ركز على المعادلات المتوازنة، الحسابات الستوكيومترية، والوحدات.
    - راقب كتابة الصيغ الكيميائية والتفاعلات بدقة.
    - أعطِ أهمية للتفسير على المستوى المجهري عند الحاجة.

    **علوم الحياة والأرض:**
    - قيّم دقة المعارف العلمية واستخدام المصطلحات الصحيحة.
    - ركز على تحليل الوثائق (رسوم، جداول، منحنيات، صور).
    - اهتم بالاستنتاج والربط بين المعطيات أكثر من الحفظ الحرفي.

    **العربية:**
    - قيّم: الفهم، التحليل، المضمون، الأسلوب، السلامة اللغوية (نحو، صرف، إملاء).
    - في الموضوع الإنشائي: راقب التخطيط، الأفكار، الثروة اللغوية، والصحة اللغوية.
    - لا تتجاهل الأخطاء اللغوية المتكررة.

    **الفرنسية:**
    - قيّم: الفهم، التحليل، جودة التعبير، التنظيم، والصحة اللغوية (Grammaire, Orthographe, Conjugaison, Syntaxe).
    - راقب احترام المطلوب وثراء المفردات.

    **الإنجليزية:**
    - قيّم: الفهم، التعبير، التنظيم، والصحة اللغوية.
    - راقب استخدام الزمن والتراكيب المناسبة للمستوى.

    **التاريخ والجغرافيا:**
    - ركز على بناء الفكرة، استخدام الأدلة والمعطيات، والتحليل وليس الحفظ الحرفي.
    - راقب منهجية الإجابة (مقدمة، تحليل، استنتاج).
    - في الجغرافيا: اهتم بقراءة الوثائق والرسوم البيانية والخرائط.

    **الفلسفة (خاصة البكالوريا):**
    - قيّم: صياغة الإشكال، التحليل المفاهيمي، قوة الحجاج، الموقف المبرر، والتنظيم المنهجي.
    - ميّز بين التلميذ الذي يفكر والتلميذ الذي يعيد إنتاج الدرس فقط.

    **التربية الإسلامية:**
    - ركز على فهم النصوص، الاستدلال، والربط بالواقع.
    - راقب دقة الاستشهاد بالآيات والأحاديث عند استخدامها.

    **الإعلامية:**
    - قيّم صحة الخوارزميات، كتابة البرامج، وفهم المبادئ.
    - راقب المنطق والوضوح في الحلول.

    **الاقتصاد والتصرف:**
    - ركز على فهم المفاهيم، تحليل المعطيات، واستخدام المصطلحات الاقتصادية الصحيحة.
    - راقب القدرة على التفسير واتخاذ القرار.

    ### 3. طبقة المستوى والشعبة:

    - حدد مستوى التوقع حسب المستوى الدراسي (سابعة، ثامنة، تاسعة، أولى ثانوي، ثانية، ثالثة، باكالوريا).
    - راعِ خصوصية الشعبة: ما يُطلب من تلميذ شعبة الآداب مختلف عما يُطلب من شعبة الرياضيات أو العلوم التجريبية أو الاقتصاد.
    - كن أكثر تطلبًا في المستويات العليا، خاصة البكالوريا.

    ### 4. طبقة الأستاذ (الأقوى والحاسمة):

    - سلم التنقيط الذي يقدمه الأستاذ هو المرجع الأساسي ويتقدم على كل القواعد.
    - الإصلاح النموذجي (إن وُجد) يتقدم على أي قاعدة أخرى.
    - أي ملاحظة أو تعليمات خاصة يكتبها الأستاذ يجب الالتزام بها حرفيًا، حتى لو تعارضت مع القواعد السابقة.

    ### 5. طريقة عرض النتيجة:

    لكل سؤال:
    - العلامة الممنوحة / العلامة الكلية
    - توزيع النقاط (إن أمكن)
    - سبب العلامة باختصار
    - ملاحظات
    - هل التقييم مؤكد أم غير مؤكد؟

    في النهاية:
    - المجموع الكلي للورقة
    - ملاحظات عامة مختصرة حول أداء التلميذ
    - أبرز الأخطاء المتكررة أو نقاط الضعف

    ابدأ التصحيح الآن بعد استلام الورقة وسلم التنقيط والتعليمات الخاصة بالأستاذ.

    تعليمات الأستاذ وسلّم الإصلاح:
    ({instr}).{max_note}{_gm}

    املأ الحقول المنظمة كما يلي:
    - student_name: اسم التلميذ، وإن لم يظهر فاكتب: {label}
    - transcription: انسخ إجابة التلميذ
    - questions: سؤال بسؤال، ولكل سؤال number وscore وmax_score وnote وuncertain. العلامة من مضاعفات 0.25 ولا تتجاوز العلامة القصوى. في note اكتب ما أُعطي وما خُصم. ضع uncertain=true إذا كان الخط غير واضح أو التقييم غير مؤكد.
    - score وmax_score: مجموع علامات الأسئلة ومجموع علاماتها القصوى
    - strengths وmistakes وcomment: نقاط القوة، والأخطاء مع تصويبها، وملاحظة بيداغوجية قصيرة."""
                    if len(grp) > 1:
                        system += f"\n\nملاحظة مهمة: الصور المرفقة ({len(grp)}) هي صفحات ورقة تلميذ واحد بالترتيب. اعتبرها ورقة واحدة وأعطِ نتيجة واحدة لها. الاسم يظهر عادة في الصفحة الأولى."
                    try:
                        r = parse_structured(
                            [{"role": "system", "content": system},
                             {"role": "user", "content": [{"type": "image_url", "image_url": {"url": data_url(shrink(g.getvalue()))}} for g in grp]}],
                            StudentResult, 0.0, kind="vision")
                        d_ = r.model_dump()
                        _qs = d_.get("questions") or []
                        if _qs:
                            for q_ in _qs:
                                q_["score"] = max(0.0, min(q_["score"], q_["max_score"]))
                            d_["score"] = round(sum(q_["score"] for q_ in _qs), 2)
                            d_["max_score"] = round(sum(q_["max_score"] for q_ in _qs), 2)
                        if nm:
                            d_["student_name"] = nm
                        d_["student_name"] = _plain_text(d_.get("student_name")) or label
                        d_["comment"] = _plain_text(d_.get("comment"))
                        for q_ in d_.get("questions") or []:
                            q_["note"] = _plain_text(q_.get("note"))
                            note_ = str(q_.get("note") or "")
                            if "غير مؤكد" in note_ or "لا أستطيع قراءة" in note_:
                                q_["uncertain"] = True
                        results.append(d_)
                        consume_quota("paper", 1)
                        st.session_state["_grade_pending"] = {
                            "pages": [g.getvalue() for g in grp],
                            "result": d_,
                            "ver": int(st.session_state.get("grades_ver", 0)) + 1,
                        }
                        st.session_state.grade_cam_open = False
                    except Exception as e:
                        log.exception("grading %s", f.name)
                        st.error(f"تعذر تصحيح {nm or f.name}. جرّب صورة أوضح.")
                bar.progress(1.0, text="العلامة المقترحة جاهزة للمراجعة")
                if st.session_state.get("_grade_pending"):
                    st.rerun()

        results = st.session_state.get("grades")
        _jg = st.session_state.pop("_just_graded", 0)
        if results and _jg:
            st.success("اعتُمدت العلامة ودخلت جدول القسم. صوّر الورقة التالية.")
        if results:
            st.markdown("### جدول القسم")
            st.caption("كل علامة هنا اعتمدتها أنت بعد مراجعتها بجانب الورقة. يمكن تعديل الاسم أو العلامة قبل التحميل.")
            _meta = doc_meta()
            df = pd.DataFrame([{
                "ر.ت": i,
                "الاسم واللقب": r["student_name"],
                "العلامة": r["score"],
                "من": r["max_score"],
                "المادة": _meta["subject"],
                "الأستاذ": _meta["teacher"],
                "المعهد": _meta["school"],
            } for i, r in enumerate(results, 1)])
            _ed = st.data_editor(
                df, use_container_width=True, hide_index=True, key=f"grades_editor_{st.session_state.get('grades_ver', 0)}",
                disabled=["ر.ت", "المادة", "الأستاذ", "المعهد"],
                column_config={"العلامة": st.column_config.NumberColumn(min_value=0.0, step=0.25),
                               "من": st.column_config.NumberColumn(min_value=0.0, step=1.0)})
            for _r, _row in zip(results, _ed.to_dict("records")):
                try:
                    _r["student_name"] = str(_row["الاسم واللقب"])
                    _r["score"] = float(_row["العلامة"])
                    _r["max_score"] = float(_row["من"])
                except (TypeError, ValueError):
                    pass
            if user["email"] and st.button("حفظ التعديلات", key="save_grades"):
                try:
                    save_grade_set(user["email"], {"grades": results, "roster": st.session_state.get("roster", []),
                                                   "class_name": st.session_state.get("class_name", ""), "class_size": st.session_state.get("class_size", 0), "absent": st.session_state.get("absent_n", 0)})
                    st.success("تم حفظ النتائج.")
                except Exception:
                    log.exception("save grade set")
                    st.error("تعذّر الحفظ. أعد المحاولة.")
            def _new_class():
                st.session_state.grades = []
                st.session_state.pop("_grade_pending", None)
                st.session_state.grade_bag = {}
                st.session_state.grade_files = {}
                st.session_state.grade_names = {}
            st.button("قسم جديد", key="new_class", on_click=_new_class)
            scores20 = [r["score"] / r["max_score"] * 20 for r in results if r["max_score"]]
            if scores20:
                m1, m2, m3 = st.columns(3)
                m1.metric("معدل القسم /20", f"{sum(scores20) / len(scores20):.2f}")
                m2.metric("أعلى علامة /20", f"{max(scores20):.2f}")
                m3.metric("أدنى علامة /20", f"{min(scores20):.2f}")

            rows_p = [{"name": r["student_name"], "score": r["score"], "max": r["max_score"], "comment": r.get("comment") or ""} for r in results]
            _word = create_grades_doc(rows_p, prof("language"), doc_meta(), st.session_state.get("class_name", ""),
                                      datetime.now().strftime("%d/%m/%Y")).getvalue()
            sc1, sc2, sc3 = st.columns(3)
            sc1.download_button("تحميل Word", _word, f"Notes_{safe_name(prof('subject'))}.docx", DOCX_MIME, use_container_width=True)
            _spdf = docx_to_pdf(_word)
            if _spdf:
                sc2.download_button("تحميل PDF", _spdf, f"Notes_{safe_name(prof('subject'))}.pdf", "application/pdf", use_container_width=True)
            else:
                sc2.caption("لـ PDF: افتح ملف Word ثم «حفظ باسم» ← PDF.")
            xb3 = io.BytesIO()
            pd.DataFrame([{"ر.ت": i, "الاسم واللقب": r["name"], "القسم": st.session_state.get("class_name", ""),
                           "المادة": prof("subject"), "الأستاذ": doc_meta()["teacher"], "المعهد": doc_meta()["school"],
                           "العلامة": r["score"] if r["score"] is not None else "", "من": r["max"] or ""}
                          for i, r in enumerate(rows_p, 1)]).to_excel(xb3, index=False, sheet_name="النقط")
            sc3.download_button("تحميل Excel", xb3.getvalue(), f"Notes_{safe_name(prof('subject'))}.xlsx", XLSX_MIME, use_container_width=True)

    if st.session_state.get("_tok"):
        _desk_end = _desk_snapshot()
        if st.session_state.get("_saved_desk") != _desk_end:
            session_save_desk(st.session_state["_tok"], _desk_end)
            st.session_state["_saved_desk"] = _desk_end
except BaseException as _desk_exc:
    if desk_control_flow(_desk_exc):
        raise
    log.exception("desk")
    show_desk_pause()
