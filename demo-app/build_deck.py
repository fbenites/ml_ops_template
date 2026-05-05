"""Build the MLflow + Airflow MLOps deck with python-pptx.

This replaces the earlier JS (pptxgenjs) build because PowerPoint flagged
that file for repair. python-pptx produces XML that PowerPoint opens
without modification — same content, same look, no repair dialog.

Run:
    pip install python-pptx lxml
    python build_deck.py [-o output.pptx]
"""
from __future__ import annotations

import argparse
import sys

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

# ============================================================================
# Palette (no `#` prefix — pure hex)
# ============================================================================
def _rgb(h: str) -> RGBColor:
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

BG_LIGHT     = _rgb("F8FAFC")
BG_DARK      = _rgb("0F172A")
BG_DARK_ALT  = _rgb("1E293B")
PRIMARY      = _rgb("0D9488")
AMBER        = _rgb("F59E0B")
AMBER_DARK   = _rgb("B45309")
AMBER_LIGHT  = _rgb("FEF3C7")
INK          = _rgb("1E293B")
INK_SOFT     = _rgb("475569")
MUTED        = _rgb("64748B")
BORDER       = _rgb("E2E8F0")
CODE_BG      = _rgb("F1F5F9")
CODE_INK     = _rgb("0F172A")
CODE_TEXT    = _rgb("E2E8F0")
WHITE        = _rgb("FFFFFF")
GREEN        = _rgb("16A34A")
RED          = _rgb("DC2626")
SLATE_94     = _rgb("94A3B8")
SLATE_CB     = _rgb("CBD5E1")

FONT_HEAD = "Calibri"
FONT_BODY = "Calibri"
FONT_MONO = "Courier New"

SW = Inches(13.333)
SH = Inches(7.5)


# ============================================================================
# Low-level helpers
# ============================================================================
def _strip_shadow(shape) -> None:
    """Disable the default shape shadow (it survives even if we don't set one)."""
    spPr = shape._element.spPr
    for tag in ("a:effectLst", "a:effectDag"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    etree.SubElement(spPr, qn("a:effectLst"))


def _set_fill(shape, color: RGBColor | None) -> None:
    if color is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = color


def _set_line(shape, color: RGBColor | None, width_pt: float = 1.0) -> None:
    if color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = color
        shape.line.width = Pt(width_pt)


def add_rect(slide, x, y, w, h, *, fill=None, line=None, line_width=1.0):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    _strip_shadow(s)
    _set_fill(s, fill)
    _set_line(s, line, line_width)
    s.text_frame.text = ""  # clear default
    return s


def add_oval(slide, x, y, w, h, *, fill=None, line=None, line_width=1.0):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL, x, y, w, h)
    _strip_shadow(s)
    _set_fill(s, fill)
    _set_line(s, line, line_width)
    s.text_frame.text = ""
    return s


def add_line(slide, x1, y1, x2, y2, color, width_pt=2.0, arrow=False):
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x1, y1, x2, y2)
    line.line.color.rgb = color
    line.line.width = Pt(width_pt)
    if arrow:
        ln = line.line._get_or_add_ln()
        for tag in ("a:tailEnd",):
            for el in ln.findall(qn(tag)):
                ln.remove(el)
        tail = etree.SubElement(ln, qn("a:tailEnd"))
        tail.set("type", "triangle")
    return line


def _apply_run(run, *, size=14, bold=False, italic=False, color=INK,
               font=FONT_BODY, char_spacing=None) -> None:
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = font
    if char_spacing is not None:
        rPr = run._r.get_or_add_rPr()
        rPr.set("spc", str(int(char_spacing * 100)))


def _zero_margins(tf) -> None:
    tf.margin_left = tf.margin_right = Pt(0)
    tf.margin_top = tf.margin_bottom = Pt(0)


def add_text(slide, x, y, w, h, text, *, size=14, bold=False, italic=False,
             color=INK, font=FONT_BODY, align=None, valign=None,
             char_spacing=None, no_margin=False):
    """One-paragraph plain-text box."""
    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    if no_margin:
        _zero_margins(tf)
    if valign is not None:
        tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    if align is not None:
        p.alignment = align
    p.text = ""
    run = p.add_run()
    run.text = text
    _apply_run(run, size=size, bold=bold, italic=italic, color=color,
               font=font, char_spacing=char_spacing)
    return box


def add_text_runs(slide, x, y, w, h, runs, *, size=13, valign=None, align=None,
                  no_margin=False, font=FONT_BODY):
    """Multi-run paragraph (rich text). `runs` = list of (text, opts)."""
    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    if no_margin:
        _zero_margins(tf)
    if valign is not None:
        tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    if align is not None:
        p.alignment = align
    p.text = ""
    for text, opts in runs:
        run = p.add_run()
        run.text = text
        _apply_run(run,
                   size=opts.get("size", size),
                   bold=opts.get("bold", False),
                   italic=opts.get("italic", False),
                   color=opts.get("color", INK),
                   font=opts.get("font", font))
    return box


def add_bullets(slide, x, y, w, h, items, *, size=12, color=INK_SOFT,
                font=FONT_BODY, line_spacing=4):
    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = ""
        if line_spacing:
            p.space_after = Pt(line_spacing)
        run = p.add_run()
        run.text = "•  " + item
        _apply_run(run, size=size, color=color, font=font)
    return box


def add_multiline(slide, x, y, w, h, lines, *, size=12, color=INK_SOFT,
                  font=FONT_BODY, line_spacing=4, italic=False):
    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if line_spacing:
            p.space_after = Pt(line_spacing)
        p.text = ""
        run = p.add_run()
        run.text = line
        _apply_run(run, size=size, color=color, font=font, italic=italic)
    return box


def add_code_block(slide, x, y, w, h, code, lang=None):
    add_rect(slide, x, y, w, h, fill=CODE_INK, line=CODE_INK)
    if lang:
        add_text(slide, x + w - Inches(1.6), y + Inches(0.05),
                 Inches(1.5), Inches(0.25), lang,
                 size=9, color=AMBER, align=PP_ALIGN.RIGHT, font=FONT_MONO,
                 no_margin=True)
    box = slide.shapes.add_textbox(x + Inches(0.18), y + Inches(0.18),
                                    w - Inches(0.36), h - Inches(0.3))
    tf = box.text_frame
    tf.word_wrap = False
    _zero_margins(tf)
    for i, line in enumerate(code.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = ""
        run = p.add_run()
        run.text = line if line else " "
        _apply_run(run, size=10, color=CODE_TEXT, font=FONT_MONO)


def add_title_bar(slide, title, eyebrow=None):
    add_rect(slide, Inches(0.5), Inches(0.55), Inches(0.18), Inches(0.55),
             fill=PRIMARY, line=PRIMARY)
    if eyebrow:
        add_text(slide, Inches(0.78), Inches(0.5), Inches(11), Inches(0.3),
                 eyebrow.upper(), size=11, bold=True, color=PRIMARY,
                 font=FONT_HEAD, char_spacing=4, no_margin=True)
        add_text(slide, Inches(0.78), Inches(0.78), Inches(12), Inches(0.7),
                 title, size=30, bold=True, color=INK, font=FONT_HEAD,
                 no_margin=True)
    else:
        add_text(slide, Inches(0.78), Inches(0.55), Inches(12), Inches(0.7),
                 title, size=30, bold=True, color=INK, font=FONT_HEAD,
                 no_margin=True)


def add_footer(slide, section, page, total):
    add_rect(slide, 0, SH - Inches(0.3), SW, Inches(0.3),
             fill=BORDER, line=BORDER)
    add_text(slide, Inches(0.4), SH - Inches(0.32), Inches(8), Inches(0.3),
             section, size=9, color=MUTED, font=FONT_BODY,
             valign=MSO_ANCHOR.MIDDLE, no_margin=True)
    add_text(slide, SW - Inches(4.4), SH - Inches(0.32),
             Inches(4), Inches(0.3),
             f"MLflow + Airflow for MLOps   ·   {page} / {total}",
             size=9, color=MUTED, font=FONT_BODY, align=PP_ALIGN.RIGHT,
             valign=MSO_ANCHOR.MIDDLE, no_margin=True)


def add_card(slide, x, y, w, h, *, title=None, body=None, color=PRIMARY,
             body_size=12):
    add_rect(slide, x, y, w, h, fill=WHITE, line=BORDER, line_width=1)
    add_rect(slide, x, y, Inches(0.08), h, fill=color, line=color)
    if title:
        add_text(slide, x + Inches(0.25), y + Inches(0.15),
                 w - Inches(0.5), Inches(0.55),
                 title, size=15, bold=True, color=INK, font=FONT_HEAD)
    if body:
        body_y = y + Inches(0.75)
        body_h = h - Inches(0.85)
        if isinstance(body, list):
            add_bullets(slide, x + Inches(0.25), body_y,
                        w - Inches(0.5), body_h,
                        body, size=body_size, color=INK_SOFT,
                        line_spacing=3)
        elif "\n" in body:
            add_multiline(slide, x + Inches(0.25), body_y,
                          w - Inches(0.5), body_h,
                          body.split("\n"), size=body_size, color=INK_SOFT,
                          line_spacing=3)
        else:
            add_text(slide, x + Inches(0.25), body_y,
                     w - Inches(0.5), body_h,
                     body, size=body_size, color=INK_SOFT)


def set_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_table(slide, x, y, w, h, rows, col_widths=None, header=True):
    """Tables with optional rich-cell `dict` entries: {"text": ..., "opts": {...}}.
    First row uses dark fill / white bold by default."""
    n_rows = len(rows)
    n_cols = len(rows[0])
    table_shape = slide.shapes.add_table(n_rows, n_cols, x, y, w, h)
    tbl = table_shape.table
    if col_widths:
        for i, cw in enumerate(col_widths):
            tbl.columns[i].width = cw
    for r, row in enumerate(rows):
        for c, cell in enumerate(row):
            tcell = tbl.cell(r, c)
            tcell.text = ""
            tcell.margin_left = Inches(0.08)
            tcell.margin_right = Inches(0.08)
            tcell.margin_top = Inches(0.05)
            tcell.margin_bottom = Inches(0.05)
            p = tcell.text_frame.paragraphs[0]
            run = p.add_run()
            if isinstance(cell, dict):
                run.text = cell["text"]
                opts = cell.get("opts", {})
                _apply_run(run,
                           size=opts.get("size", 11),
                           bold=opts.get("bold", False),
                           color=opts.get("color", INK),
                           font=opts.get("font", FONT_BODY))
                if "fill" in opts:
                    tcell.fill.solid()
                    tcell.fill.fore_color.rgb = opts["fill"]
            else:
                run.text = cell
                if header and r == 0:
                    _apply_run(run, size=11, bold=True, color=WHITE)
                    tcell.fill.solid()
                    tcell.fill.fore_color.rgb = INK
                else:
                    _apply_run(run, size=11, color=INK)
    return table_shape


def section_divider(prs, num, label, sub):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, BG_DARK)
    add_text(slide, Inches(0.7), Inches(1.4), Inches(4), Inches(3.5),
             f"0{num}", size=160, bold=True, color=PRIMARY, font=FONT_HEAD,
             no_margin=True)
    add_rect(slide, Inches(5.4), Inches(2.2), Inches(0.08), Inches(2.5),
             fill=PRIMARY, line=PRIMARY)
    add_text(slide, Inches(5.7), Inches(2.2), Inches(6), Inches(0.4),
             "PART", size=14, bold=True, color=AMBER, char_spacing=8,
             font=FONT_HEAD, no_margin=True)
    add_text(slide, Inches(5.7), Inches(2.6), Inches(7.2), Inches(1.2),
             label, size=44, bold=True, color=WHITE, font=FONT_HEAD,
             no_margin=True)
    if sub:
        add_text(slide, Inches(5.7), Inches(3.9), Inches(7.2), Inches(1),
                 sub, size=18, color=SLATE_94, font=FONT_BODY,
                 no_margin=True)
    return slide


def blank_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


# ============================================================================
# Slide builders
# ============================================================================

def slide_title(prs):
    s = blank_slide(prs); set_bg(s, BG_DARK)
    add_rect(s, 0, 0, Inches(0.4), SH, fill=PRIMARY, line=PRIMARY)
    add_text(s, Inches(1), Inches(1.6), Inches(11), Inches(0.4),
             "ENGINEERING DEEP DIVE", size=14, bold=True, color=AMBER,
             char_spacing=8, font=FONT_HEAD, no_margin=True)
    add_text(s, Inches(1), Inches(2.1), Inches(11), Inches(1.3),
             "MLflow + Airflow for MLOps",
             size=54, bold=True, color=WHITE, font=FONT_HEAD, no_margin=True)
    add_text(s, Inches(1), Inches(3.5), Inches(11), Inches(0.8),
             "Continuous training and deployment, end to end",
             size=24, italic=True, color=SLATE_94, font=FONT_BODY,
             no_margin=True)
    add_oval(s, Inches(1), Inches(5.0), Inches(0.45), Inches(0.45),
             fill=PRIMARY, line=PRIMARY)
    add_oval(s, Inches(2.6), Inches(5.0), Inches(0.45), Inches(0.45),
             fill=AMBER, line=AMBER)
    add_oval(s, Inches(4.2), Inches(5.0), Inches(0.45), Inches(0.45),
             fill=PRIMARY, line=PRIMARY)
    add_line(s, Inches(1.45), Inches(5.225), Inches(2.6), Inches(5.225),
             _rgb("475569"), width_pt=2)
    add_line(s, Inches(3.05), Inches(5.225), Inches(4.2), Inches(5.225),
             _rgb("475569"), width_pt=2)
    add_text(s, Inches(0.85), Inches(5.55), Inches(5), Inches(0.4),
             "Track  ·  Orchestrate  ·  Deploy",
             size=14, color=SLATE_CB, font=FONT_BODY, no_margin=True)
    add_text(s, Inches(1), Inches(6.6), Inches(11), Inches(0.3),
             "MokU  ·  May 2026  ·  ~58 slides",
             size=12, color=MUTED, font=FONT_BODY, no_margin=True)


def slide_agenda(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "What we'll cover", "Agenda")
    items = [
        ("01", "The MLOps problem", "Why notebooks don't ship; CD4ML; reference architecture"),
        ("02", "MLflow deep dive", "Tracking, Models, Registry; signatures; alias-based promotion"),
        ("03", "Airflow deep dive", "DAGs, operators, executors; ML pipeline patterns"),
        ("04", "CI/CD for ML", "Continuous training, deployment patterns, drift triggers"),
        ("05", "Demo + dashboard", "End-to-end sklearn pipeline + Streamlit operator panel"),
        ("06", "Dockerization", "When to containerize, decision matrix, compose to k8s"),
        ("07", "Alternatives & criteria", "W&B, Prefect, Dagster, Kubeflow, SageMaker — when to pick what"),
    ]
    for i, (n, t, d) in enumerate(items):
        col, row = i % 2, i // 2
        x = Inches(0.6 + col * 6.2)
        y = Inches(1.7 + row * 1.05)
        w, h = Inches(5.9), Inches(0.95)
        add_rect(s, x, y, w, h, fill=WHITE, line=BORDER, line_width=1)
        add_rect(s, x, y, Inches(0.06), h, fill=PRIMARY, line=PRIMARY)
        add_text(s, x + Inches(0.2), y + Inches(0.1), Inches(0.8), Inches(0.7),
                 n, size=26, bold=True, color=PRIMARY, font=FONT_HEAD)
        add_text(s, x + Inches(1.1), y + Inches(0.1),
                 w - Inches(1.2), Inches(0.4),
                 t, size=15, bold=True, color=INK, font=FONT_HEAD)
        add_text(s, x + Inches(1.1), y + Inches(0.45),
                 w - Inches(1.2), Inches(0.45),
                 d, size=11, color=MUTED, font=FONT_BODY)
    add_footer(s, "Agenda", page, total)


# ---------- Section 1 -------------------------------------------------------
SEC1 = "Part 1 · The MLOps problem"

def slide_notebook_to_prod(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "From notebook to production", "The gap")
    # left
    add_rect(s, Inches(0.5), Inches(1.7), Inches(5.5), Inches(5.0),
             fill=WHITE, line=BORDER)
    add_rect(s, Inches(0.5), Inches(1.7), Inches(5.5), Inches(0.5),
             fill=CODE_BG, line=CODE_BG)
    add_text(s, Inches(0.7), Inches(1.72), Inches(5), Inches(0.45),
             "Research / notebook", size=14, bold=True, color=INK,
             font=FONT_HEAD, valign=MSO_ANCHOR.MIDDLE, no_margin=True)
    add_bullets(s, Inches(0.7), Inches(2.4), Inches(5.1), Inches(4.1), [
        "ad-hoc data pulls in cells",
        "global state, hidden cell order",
        "no metric history, no provenance",
        "model = pickle on someone's laptop",
        "deploy = email to backend team",
        "retrain = manual rerun, hopefully",
    ], size=13, line_spacing=6)
    # arrow
    add_text(s, Inches(6.25), Inches(4.0), Inches(0.8), Inches(0.8),
             "➜", size=44, bold=True, color=AMBER,
             align=PP_ALIGN.CENTER, no_margin=True)
    # right
    add_rect(s, Inches(7.3), Inches(1.7), Inches(5.5), Inches(5.0),
             fill=WHITE, line=BORDER)
    add_rect(s, Inches(7.3), Inches(1.7), Inches(5.5), Inches(0.5),
             fill=PRIMARY, line=PRIMARY)
    add_text(s, Inches(7.5), Inches(1.72), Inches(5), Inches(0.45),
             "Production / service", size=14, bold=True, color=WHITE,
             font=FONT_HEAD, valign=MSO_ANCHOR.MIDDLE, no_margin=True)
    add_bullets(s, Inches(7.5), Inches(2.4), Inches(5.1), Inches(4.1), [
        "versioned data + reproducible pipelines",
        "every run logged with params + metrics",
        "model registry as the single source of truth",
        "automatic deploy on metric gate",
        "monitoring + drift triggers retraining",
        "audit trail back to the commit",
    ], size=13, line_spacing=6)
    add_footer(s, SEC1, page, total)


def slide_lifecycle(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "The ML lifecycle (CD4ML view)", "Three intertwined cycles")
    stages = [
        ("Data", "ingest, validate,\nversion"),
        ("Model", "train, tune,\nevaluate"),
        ("Code", "pipelines, tests,\ninfra"),
        ("Deploy", "serve, monitor,\nretrain"),
    ]
    for i, (t, d) in enumerate(stages):
        x = Inches(0.7 + i * 3.1)
        y = Inches(2.0)
        add_oval(s, x, y, Inches(2.7), Inches(2.7),
                 fill=WHITE, line=PRIMARY, line_width=3)
        add_text(s, x, y + Inches(0.4), Inches(2.7), Inches(0.7),
                 str(i + 1), size=26, bold=True, color=PRIMARY,
                 align=PP_ALIGN.CENTER, font=FONT_HEAD, no_margin=True)
        add_text(s, x, y + Inches(1.05), Inches(2.7), Inches(0.5),
                 t, size=18, bold=True, color=INK,
                 align=PP_ALIGN.CENTER, font=FONT_HEAD, no_margin=True)
        add_multiline(s, x + Inches(0.2), y + Inches(1.55),
                      Inches(2.3), Inches(0.9),
                      d.split("\n"), size=11, color=MUTED)
        if i < len(stages) - 1:
            add_line(s, x + Inches(2.7), y + Inches(1.35),
                     x + Inches(3.1), y + Inches(1.35),
                     AMBER, width_pt=3, arrow=True)
    add_text(s, Inches(0.7), Inches(5.4), Inches(12), Inches(0.6),
             "CI / CT / CD wrap all four stages — the same cycle repeats every time data, code, or environment changes.",
             size=14, italic=True, color=INK_SOFT, align=PP_ALIGN.CENTER,
             font=FONT_BODY)
    add_rect(s, Inches(0.7), Inches(6.1), Inches(12), Inches(0.85),
             fill=CODE_BG, line=BORDER)
    add_text_runs(s, Inches(0.9), Inches(6.15), Inches(11.7), Inches(0.75), [
        ("CI", {"bold": True, "color": PRIMARY}),
        (" test code + data contracts   ", {"color": INK_SOFT}),
        ("·  CT", {"bold": True, "color": PRIMARY}),
        (" retrain on schedule / drift   ", {"color": INK_SOFT}),
        ("·  CD", {"bold": True, "color": PRIMARY}),
        (" promote model + roll out service", {"color": INK_SOFT}),
    ], size=14, valign=MSO_ANCHOR.MIDDLE, no_margin=True)
    add_footer(s, SEC1, page, total)


def slide_what_is_mlops(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "What MLOps actually is", "Definition")
    add_text(s, Inches(0.7), Inches(1.7), Inches(12), Inches(0.9),
             "MLOps = DevOps + Data Engineering + ML — the practice of "
             "shipping, operating, and improving machine-learning systems "
             "with the same rigor as any other production software.",
             size=16, italic=True, color=INK_SOFT, font=FONT_BODY)
    cards = [
        ("Reproducibility", "Same code + same data + same env = same model."),
        ("Automation", "Every step in the lifecycle is callable from a pipeline, not a person."),
        ("Observability", "Metrics, lineage and drift are visible — for data, models and predictions."),
    ]
    for i, (t, d) in enumerate(cards):
        add_card(s, Inches(0.7 + i * 4.15), Inches(3.0),
                 Inches(3.85), Inches(3.5), title=t, body=d)
    add_text(s, Inches(0.7), Inches(6.6), Inches(12), Inches(0.4),
             "MLflow + Airflow give you 80% of these three axes for the cost of a docker-compose.",
             size=12, italic=True, color=MUTED, align=PP_ALIGN.CENTER,
             font=FONT_BODY)
    add_footer(s, SEC1, page, total)


def slide_why_mlflow_airflow(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Why MLflow + Airflow", "Positioning")
    add_card(s, Inches(0.7), Inches(1.7), Inches(5.9), Inches(5.0),
             title="MLflow — the model side", color=PRIMARY,
             body=[
                 "Tracks every experiment, model, and metric",
                 "Model Registry: versioning + alias-based promotion",
                 "Pluggable backends (Postgres, S3/MinIO, GCS, Azure)",
                 "Open source, Apache-2.0, vendor-neutral",
                 "Great Python SDK; REST API for everything else",
             ], body_size=13)
    add_card(s, Inches(6.7), Inches(1.7), Inches(5.9), Inches(5.0),
             title="Airflow — the orchestration side", color=AMBER,
             body=[
                 "Schedule and chain heterogeneous tasks",
                 "Mature: 9+ years, huge operator catalog",
                 "Backfills, retries, SLAs out of the box",
                 "Web UI for ops + lineage of every run",
                 "Runs the same DAG locally, on k8s, on managed",
             ], body_size=13)
    add_footer(s, SEC1, page, total)


def slide_reference_architecture(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Reference architecture", "How the pieces fit")
    boxes = [
        (0.6,  2.3, 2.0, "Data\nsources",                          MUTED),
        (3.0,  2.3, 2.4, "Airflow DAG\nvalidate · train · evaluate", AMBER),
        (5.8,  2.3, 2.4, "MLflow\ntracking server",                PRIMARY),
        (8.6,  2.3, 2.2, "Model\nRegistry",                        PRIMARY),
        (11.0, 2.3, 1.9, "FastAPI\npredictor",                     PRIMARY),
    ]
    for i, (x, y, w, label, color) in enumerate(boxes):
        bx = Inches(x); by = Inches(y); bw = Inches(w); bh = Inches(1.4)
        add_rect(s, bx, by, bw, bh, fill=WHITE, line=color, line_width=2)
        add_rect(s, bx, by, bw, Inches(0.3), fill=color, line=color)
        add_multiline(s, bx, by + Inches(0.4), bw, Inches(1.0),
                      label.split("\n"), size=12, color=INK,
                      line_spacing=2)
        if i < len(boxes) - 1:
            nx = Inches(boxes[i + 1][0])
            add_line(s, bx + bw, by + Inches(0.7),
                     nx, by + Inches(0.7),
                     INK, width_pt=2, arrow=True)
    # bottom row: predictions + dashboard
    add_rect(s, Inches(11.0), Inches(4.4), Inches(1.9), Inches(1.0),
             fill=WHITE, line=MUTED, line_width=2)
    add_rect(s, Inches(11.0), Inches(4.4), Inches(1.9), Inches(0.3),
             fill=MUTED, line=MUTED)
    add_multiline(s, Inches(11.0), Inches(4.75), Inches(1.9), Inches(0.6),
                  ["Postgres", "predictions table"],
                  size=11, color=INK)
    add_line(s, Inches(11.95), Inches(3.7),
             Inches(11.95), Inches(4.4),
             MUTED, width_pt=2, arrow=True)
    add_rect(s, Inches(5.8), Inches(4.4), Inches(4.4), Inches(1.0),
             fill=WHITE, line=AMBER, line_width=2)
    add_rect(s, Inches(5.8), Inches(4.4), Inches(4.4), Inches(0.3),
             fill=AMBER, line=AMBER)
    add_text(s, Inches(5.8), Inches(4.78), Inches(4.4), Inches(0.5),
             "Streamlit dashboard  ·  predictions · model history · retrain",
             size=11, bold=True, color=INK, align=PP_ALIGN.CENTER,
             font=FONT_HEAD, valign=MSO_ANCHOR.MIDDLE, no_margin=True)
    # connections
    add_line(s, Inches(10.2), Inches(4.9), Inches(11.0), Inches(4.9),
             AMBER, width_pt=2, arrow=True)
    add_line(s, Inches(7.0), Inches(4.4), Inches(7.0), Inches(3.7),
             AMBER, width_pt=2, arrow=True)
    add_line(s, Inches(5.8), Inches(4.9), Inches(4.2), Inches(4.9),
             AMBER, width_pt=2, arrow=True)
    add_text(s, Inches(0.6), Inches(5.7), Inches(12.4), Inches(0.4),
             "dashboard ↻ trigger retrain  ·  drift / KPI dip closes the loop",
             size=12, italic=True, color=AMBER_DARK,
             align=PP_ALIGN.CENTER, font=FONT_BODY)
    add_text_runs(s, Inches(0.7), Inches(6.35), Inches(12), Inches(0.5), [
        ("Storage layer:", {"bold": True, "color": INK}),
        (" Postgres (metadata + predictions)  ·  S3 / MinIO (artifacts)  ·  Git (code)  ·  feature store (optional)",
         {"color": INK_SOFT}),
    ], size=12)
    add_footer(s, SEC1, page, total)


def slide_mermaid(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Same architecture as Mermaid",
                  "demo-app/architecture.mermaid")
    add_text(s, Inches(0.7), Inches(1.65), Inches(12), Inches(0.55),
             "The diagram above is also checked into the repo as a Mermaid "
             "file. Render in mermaid.live, VS Code's Markdown preview, or "
             "via mmdc — keeps the architecture text-diffable.",
             size=13, color=INK_SOFT, font=FONT_BODY)
    code = (
        'flowchart LR\n'
        '  subgraph DATA["Data layer"]\n'
        '    SRC[(Data warehouse / CSV)]\n'
        '  end\n'
        '  subgraph ORCH["Orchestration · Airflow"]\n'
        '    DAG["DAG"] --- T1["validate"] --> T2["train"] --> T3["evaluate"]\n'
        '            --> T4["promote"] --> T5["reload"] --> T6["smoke"]\n'
        '  end\n'
        '  subgraph TRACK["Tracking · MLflow"]\n'
        '    MLF["tracking server"] --- REG["Model Registry"]\n'
        '    MLF --> BS[("Postgres")] ; MLF --> AS[("MinIO / S3")]\n'
        '  end\n'
        '  subgraph SERVE["Serving + Insight"]\n'
        '    API["FastAPI :8000"] --> PRED[("predictions")]\n'
        '    DASH["Streamlit :8501"] --> PRED ; DASH --> MLF ; DASH --> ORCH\n'
        '  end\n'
        '  SRC --> T1 ; T2 -- log run+model --> MLF ; T4 -- @champion --> REG\n'
        '  T5 -- POST /reload --> API ; API -- models:/...@champion --> REG\n'
        '  DASH -. drift / KPI dip .-> ORCH'
    )
    add_code_block(s, Inches(0.7), Inches(2.3), Inches(12), Inches(4.3),
                   code, lang="mermaid")
    add_text(s, Inches(0.7), Inches(6.7), Inches(12), Inches(0.3),
             "Edit it in the same PR as the code change — keeps drawings honest.",
             size=11, italic=True, color=MUTED, font=FONT_BODY)
    add_footer(s, SEC1, page, total)


# ---------- Section 2 — MLflow ---------------------------------------------
SEC2 = "Part 2 · MLflow deep dive"

def slide_mlflow_components(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Four MLflow components", "Overview")
    comps = [
        ("Tracking", "Log runs: params, metrics, tags, artifacts. The audit log of your experiments."),
        ("Models",   "Standard packaging: MLmodel file + flavors (sklearn, pytorch, pyfunc). Load anywhere."),
        ("Registry", "Versioned, named models with aliases (@champion / @challenger) and stage tags."),
        ("Projects", "Reproducible code packaging via MLproject + conda/docker. Less common in 2025+."),
    ]
    for i, (t, d) in enumerate(comps):
        col, row = i % 2, i // 2
        add_card(s, Inches(0.7 + col * 6.2), Inches(1.7 + row * 2.5),
                 Inches(5.9), Inches(2.3), title=t, body=d, body_size=13)
    add_footer(s, SEC2, page, total)


def slide_tracking_concepts(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "MLflow Tracking — concepts", "What gets logged where")
    items = [
        ("Experiment", 'logical bucket\n("income-classification")', 0.7),
        ("Run",        "one execution\n(params + metrics + artifacts)", 4.0),
        ("Artifact",   "any file\n(model, plot, csv, html)", 7.3),
        ("Model",      "registered + versioned\nin the Registry", 10.6),
    ]
    for i, (t, d, x) in enumerate(items):
        bx = Inches(x); by = Inches(2.0); bw = Inches(2.4); bh = Inches(1.7)
        add_rect(s, bx, by, bw, bh, fill=WHITE, line=PRIMARY, line_width=2)
        add_text(s, bx, by + Inches(0.1), bw, Inches(0.5),
                 t, size=16, bold=True, color=PRIMARY,
                 align=PP_ALIGN.CENTER, font=FONT_HEAD, no_margin=True)
        add_multiline(s, bx + Inches(0.1), by + Inches(0.6),
                      bw - Inches(0.2), Inches(1.0),
                      d.split("\n"), size=10, color=INK_SOFT)
        if i < len(items) - 1:
            nx = Inches(items[i + 1][2])
            add_line(s, bx + bw, by + Inches(0.85),
                     nx, by + Inches(0.85),
                     AMBER, width_pt=2, arrow=True)
    rows = [
        ["Log this", "API", "Why"],
        ["hyperparameters", "log_param / log_params", "reproducibility, debugging"],
        ["evaluation metrics", "log_metric / log_metrics", "promotion gate, comparison"],
        ["model + signature", "mlflow.<flavor>.log_model", "deploy, reload"],
        ["plots, confusion matrix", "log_artifact / log_figure", "review, audit"],
        ["data hash, code commit", "set_tag / log_param", "lineage"],
    ]
    add_table(s, Inches(0.7), Inches(4.1), Inches(12), Inches(2.5),
              rows, col_widths=[Inches(3.0), Inches(4.0), Inches(5.0)])
    add_footer(s, SEC2, page, total)


def slide_tracking_code(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Tracking in 20 lines", "Hands-on")
    code = (
        'import mlflow, mlflow.sklearn\n'
        'from mlflow.models.signature import infer_signature\n\n'
        'mlflow.set_tracking_uri("http://mlflow:5000")\n'
        'mlflow.set_experiment("income-classification")\n\n'
        'with mlflow.start_run(run_name="gb-baseline") as run:\n'
        '    mlflow.log_params({"n_estimators": 200, "max_depth": 3})\n'
        '    pipe.fit(X_train, y_train)\n\n'
        '    pred = pipe.predict(X_test)\n'
        '    mlflow.log_metric("f1", f1_score(y_test, pred))\n\n'
        '    sig = infer_signature(X_train.head(5), pipe.predict(X_train.head(5)))\n'
        '    mlflow.sklearn.log_model(\n'
        '        sk_model=pipe, artifact_path="model",\n'
        '        signature=sig, input_example=X_train.head(2),\n'
        '        registered_model_name="income-classifier",   # auto-register\n'
        '    )\n'
        '    print(run.info.run_id)'
    )
    add_code_block(s, Inches(0.7), Inches(1.7), Inches(12), Inches(4.3),
                   code, lang="python")
    add_text(s, Inches(0.7), Inches(6.2), Inches(12), Inches(0.4),
             "That's it. The run, params, metric, model, signature, and a "
             "registered version are all persisted.",
             size=13, italic=True, color=MUTED, font=FONT_BODY)
    add_footer(s, SEC2, page, total)


def slide_models_flavors(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "MLflow Models — flavors + MLmodel", "Packaging")
    add_text_runs(s, Inches(0.7), Inches(1.7), Inches(12), Inches(0.9), [
        ("An MLflow model is a directory containing an ", {"color": INK_SOFT}),
        ("MLmodel", {"bold": True, "color": INK, "font": FONT_MONO}),
        (" manifest plus the artifacts. The manifest declares one or more ",
         {"color": INK_SOFT}),
        ("flavors", {"bold": True, "color": INK}),
        (" — interchangeable interfaces for loading the model.",
         {"color": INK_SOFT}),
    ], size=14)
    code = (
        'artifact_path: model\n'
        'flavors:\n'
        '  python_function:\n'
        '    loader_module: mlflow.sklearn\n'
        '    python_version: 3.11.9\n'
        '    env: conda.yaml\n'
        '  sklearn:\n'
        '    sklearn_version: 1.5.0\n'
        '    pickled_model: model.pkl\n'
        'signature:\n'
        '  inputs: \'[{"name":"age","type":"long"}, ...]\'\n'
        '  outputs: \'[{"type":"long"}]\'\n'
        'mlflow_version: 2.14.3\n'
        'run_id: 5f9c...\n'
        'model_uuid: e3a8...'
    )
    add_code_block(s, Inches(0.7), Inches(2.7), Inches(6.5), Inches(4.0),
                   code, lang="MLmodel")
    add_text(s, Inches(7.5), Inches(2.7), Inches(5), Inches(0.4),
             "Common flavors", size=16, bold=True, color=INK,
             font=FONT_HEAD)
    add_bullets(s, Inches(7.5), Inches(3.15), Inches(5.2), Inches(3.5), [
        "python_function — universal pyfunc loader",
        "sklearn / pytorch / tensorflow / keras",
        "xgboost / lightgbm / catboost",
        "huggingface (transformers + diffusers)",
        "spark / onnx / openai",
        "pyfunc (custom code) — your own classes",
    ], size=13, line_spacing=4)
    add_footer(s, SEC2, page, total)


def slide_signatures(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Signatures and input examples", "Why bother")
    cards = [
        ("Schema enforcement", "Wrong-shape inputs fail fast at /predict instead of producing nonsense."),
        ("Self-documenting", "FastAPI / Swagger UI auto-generates from the signature — no separate spec."),
        ("Auto-conversion", "MLflow coerces dict/json into the right pandas / tensor shape."),
        ("Auto-deploy", "Required by mlflow models serve, build-docker, SageMaker / Azure ML."),
    ]
    for i, (t, d) in enumerate(cards):
        col, row = i % 2, i // 2
        add_card(s, Inches(0.7 + col * 6.2), Inches(1.7 + row * 2.4),
                 Inches(5.9), Inches(2.2), title=t, body=d)
    add_text(s, Inches(0.7), Inches(6.5), Inches(12), Inches(0.4),
             "Always pass signature= AND input_example= to log_model().  Treat it as non-optional.",
             size=13, bold=True, italic=True, color=AMBER_DARK,
             align=PP_ALIGN.CENTER, font=FONT_BODY)
    add_footer(s, SEC2, page, total)


def slide_autologging(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Autologging", "When you don't want to write log_* calls")
    code = (
        'import mlflow\n\n'
        '# turn on for everything supported (sklearn, xgb, lightgbm,\n'
        '# pytorch, keras, tensorflow, statsmodels, gluon, ...)\n'
        'mlflow.autolog()\n\n'
        '# or per-library, with finer control:\n'
        'mlflow.sklearn.autolog(\n'
        '    log_input_examples=True,\n'
        '    log_model_signatures=True,\n'
        '    log_models=True,\n'
        '    max_tuning_runs=20,            # log top-N for grid search\n'
        ')\n\n'
        'with mlflow.start_run():\n'
        '    pipe.fit(X_train, y_train)\n'
        '    # params, training metrics, model, sample input\n'
        '    # — all captured automatically.'
    )
    add_code_block(s, Inches(0.7), Inches(1.7), Inches(6.0), Inches(4.5),
                   code, lang="python")
    add_card(s, Inches(7.0), Inches(1.7), Inches(5.8), Inches(2.1),
             title="Pros", color=GREEN,
             body=[
                 "Zero boilerplate; great for prototyping",
                 "Captures all hyperparams (incl. defaults)",
                 "Hooks into sklearn GridSearchCV per-fold",
             ])
    add_card(s, Inches(7.0), Inches(4.05), Inches(5.8), Inches(2.15),
             title="Cons / pitfalls", color=RED,
             body=[
                 "Logs eval metrics on training data only",
                 "Can balloon artifact size on big runs",
                 "Custom metrics / business KPIs still manual",
             ])
    add_footer(s, SEC2, page, total)


def slide_registry_concepts(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Model Registry — alias-based promotion", "MLflow 2.x model")
    add_text(s, Inches(0.7), Inches(1.7), Inches(12), Inches(0.85),
             "MLflow 2.x replaced the old stages (None / Staging / Production "
             "/ Archived) with arbitrary aliases. Use them like git tags: "
             "@champion, @challenger, @canary, @v2025-Q3.",
             size=14, color=INK_SOFT, font=FONT_BODY)
    xs = [4.5, 6.5, 8.5, 10.5]
    labels = ["v1", "v2", "v3", "v4"]
    for i, x in enumerate(xs):
        add_rect(s, Inches(x), Inches(4.3), Inches(1.6), Inches(1.2),
                 fill=PRIMARY if i == 2 else WHITE,
                 line=PRIMARY, line_width=2)
        add_text(s, Inches(x), Inches(4.55), Inches(1.6), Inches(0.7),
                 labels[i], size=22, bold=True,
                 color=WHITE if i == 2 else PRIMARY,
                 align=PP_ALIGN.CENTER, font=FONT_HEAD, no_margin=True)
    add_text(s, Inches(8.4), Inches(3.6), Inches(2.0), Inches(0.4),
             "@champion", size=14, bold=True, color=AMBER,
             align=PP_ALIGN.CENTER, font=FONT_MONO, no_margin=True)
    add_line(s, Inches(9.3), Inches(4.0), Inches(9.3), Inches(4.3),
             AMBER, width_pt=2, arrow=True)
    add_text(s, Inches(5.5), Inches(5.65), Inches(2.0), Inches(0.4),
             "@challenger", size=14, bold=True, color=MUTED,
             align=PP_ALIGN.CENTER, font=FONT_MONO, no_margin=True)
    add_line(s, Inches(6.5), Inches(5.5), Inches(6.5), Inches(5.6),
             MUTED, width_pt=2)
    add_card(s, Inches(0.7), Inches(4.0), Inches(3.5), Inches(2.5),
             title="Promote", color=AMBER, body=[
                 "set_registered_model_alias(name, 'champion', 3)",
                 "Atomic; multiple aliases per version",
                 "Query: models:/<name>@champion",
             ], body_size=11)
    add_footer(s, SEC2, page, total)


def slide_registry_code(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Promote and load by alias", "Hands-on")
    code1 = (
        'from mlflow.tracking import MlflowClient\n'
        'client = MlflowClient()\n\n'
        '# ----- promote --------------------------------------------------\n'
        'candidate_version = "5"\n'
        'client.set_registered_model_alias(\n'
        '    name="income-classifier",\n'
        '    alias="champion",\n'
        '    version=candidate_version,\n'
        ')\n'
        'client.set_model_version_tag(\n'
        '    "income-classifier", candidate_version,\n'
        '    key="promoted_metric", value="f1=0.71",\n'
        ')'
    )
    code2 = (
        'import mlflow\n\n'
        '# ----- load in a service ----------------------------------------\n'
        'model = mlflow.pyfunc.load_model(\n'
        '    "models:/income-classifier@champion"\n'
        ')\n'
        'preds = model.predict(features_df)\n\n'
        '# Optional: shadow / canary by loading both\n'
        'champ = mlflow.pyfunc.load_model(\n'
        '    "models:/income-classifier@champion")\n'
        'chal  = mlflow.pyfunc.load_model(\n'
        '    "models:/income-classifier@challenger")'
    )
    add_code_block(s, Inches(0.7), Inches(1.7), Inches(6.0), Inches(4.8),
                   code1, lang="python")
    add_code_block(s, Inches(7.0), Inches(1.7), Inches(5.7), Inches(4.8),
                   code2, lang="python (server)")
    add_text(s, Inches(0.7), Inches(6.7), Inches(12), Inches(0.4),
             "models:/<name>@<alias> resolves to the current version atomically — no rolling-deploy gymnastics.",
             size=13, italic=True, color=MUTED, font=FONT_BODY)
    add_footer(s, SEC2, page, total)


def slide_mlflow_arch(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "MLflow architecture", "Three storage tiers")

    def draw(x, y, w, h, label, sub, color):
        bx, by, bw, bh = Inches(x), Inches(y), Inches(w), Inches(h)
        add_rect(s, bx, by, bw, bh, fill=WHITE, line=color, line_width=2)
        add_rect(s, bx, by, bw, Inches(0.35), fill=color, line=color)
        add_text(s, bx, by + Inches(0.02), bw, Inches(0.32),
                 label, size=13, bold=True, color=WHITE,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
                 font=FONT_HEAD, no_margin=True)
        add_multiline(s, bx + Inches(0.2), by + Inches(0.45),
                      bw - Inches(0.4), bh - Inches(0.5),
                      sub.split("\n"), size=11, color=INK_SOFT,
                      line_spacing=2)

    draw(0.7, 2.3, 2.6, 1.6, "Client", "training script,\nairflow worker, notebook", AMBER)
    draw(4.4, 2.3, 3.2, 1.6, "Tracking server", "REST API, UI,\nauth proxy", PRIMARY)
    draw(8.7, 1.5, 3.7, 1.6, "Backend store", "Postgres / MySQL\nruns, params, metrics", PRIMARY)
    draw(8.7, 3.6, 3.7, 1.6, "Artifact store", "S3 / GCS / MinIO\nmodels, plots, files", PRIMARY)

    add_line(s, Inches(3.3), Inches(3.1), Inches(4.4), Inches(3.1),
             INK, width_pt=2, arrow=True)
    add_line(s, Inches(7.6), Inches(3.1), Inches(8.7), Inches(2.3),
             INK, width_pt=2, arrow=True)
    add_line(s, Inches(7.6), Inches(3.1), Inches(8.7), Inches(4.4),
             INK, width_pt=2, arrow=True)

    add_rect(s, Inches(0.7), Inches(5.6), Inches(12), Inches(1.3),
             fill=CODE_BG, line=BORDER)
    add_text(s, Inches(1.0), Inches(5.7), Inches(5), Inches(0.4),
             "⚠ Production note", size=14, bold=True, color=AMBER_DARK,
             font=FONT_HEAD)
    add_text(s, Inches(1.0), Inches(6.05), Inches(11.5), Inches(0.85),
             "Run mlflow server with --serve-artifacts so clients never need "
             "direct S3 credentials. Otherwise every notebook needs AWS keys, "
             "which is how secrets leak.",
             size=12, color=INK_SOFT, font=FONT_BODY)
    add_footer(s, SEC2, page, total)


def slide_mlflow_projects(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "MLflow Projects (briefly)", "Reproducible packaging")
    add_text(s, Inches(0.7), Inches(1.7), Inches(12), Inches(0.8),
             "An MLproject file declares entry points + environment (conda or "
             "docker). mlflow run packages and executes — locally, on "
             "Databricks, or against a Kubernetes cluster.",
             size=14, color=INK_SOFT, font=FONT_BODY)
    code = (
        'name: income-classifier\n'
        'docker_env:\n'
        '  image: mlflow/income-train:1.4\n'
        'entry_points:\n'
        '  main:\n'
        '    parameters:\n'
        '      n_estimators: { type: int, default: 200 }\n'
        '      max_depth:    { type: int, default: 3 }\n'
        '    command: >\n'
        '      python src/train.py\n'
        '        --n-estimators {n_estimators}\n'
        '        --max-depth {max_depth}'
    )
    add_code_block(s, Inches(0.7), Inches(2.6), Inches(6.5), Inches(3.8),
                   code, lang="MLproject")
    add_card(s, Inches(7.4), Inches(2.6), Inches(5.4), Inches(3.8),
             title="Reality check (2025)", color=AMBER, body=[
                 "Less used than a few years ago",
                 "Most teams orchestrate with Airflow / Prefect / Dagster instead",
                 "Still useful for one-off mlflow run experiments",
                 "Skip it if you already have a DAG runner",
             ])
    add_footer(s, SEC2, page, total)


def slide_mlflow_gotchas(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "MLflow gotchas", "Stuff you'll hit on day 30")
    items = [
        ("SQLite is for laptops",
         "It locks under any concurrency. Use Postgres / MySQL for the backend store from day one."),
        ("Default file:// artifact store",
         "Means workers need shared filesystem. Always configure S3/MinIO via --artifacts-destination."),
        ("Auto-logged eval metrics are training-side",
         "Add holdout metrics manually. Otherwise your promotion gate is comparing apples to apples-on-train."),
        ("Run IDs are not git commits",
         "Set a tag mlflow.source.git.commit (or use mlflow.set_tag('commit', sha))."),
        ("Registry requires DB backend",
         "file:// store cannot host the Registry. People hit this when first prototyping."),
        ("Aliases are global, not per-stage",
         "There's no built-in env separation. Use one Registry per env, or prefix aliases."),
    ]
    for i, (t, d) in enumerate(items):
        col, row = i % 2, i // 2
        add_card(s, Inches(0.6 + col * 6.3), Inches(1.7 + row * 1.65),
                 Inches(6.0), Inches(1.55),
                 title=t, body=d, color=AMBER)
    add_footer(s, SEC2, page, total)


# ---------- Section 3 — Airflow ---------------------------------------------
SEC3 = "Part 3 · Airflow deep dive"

def slide_airflow_concepts(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Airflow vocabulary", "Concepts in 30 seconds")
    items = [
        ("DAG", "directed acyclic graph of tasks. One DAG file = one pipeline."),
        ("Task", "a unit of work, instance of an operator."),
        ("Operator", "PythonOperator, BashOperator, KubernetesPodOperator, ..."),
        ("Scheduler", "decides what to run when. Single point of timing."),
        ("Executor", "where tasks run: Local, Celery, Kubernetes, CeleryKubernetes."),
        ("XCom", "small message passing between tasks (≤ a few MB)."),
    ]
    for i, (t, d) in enumerate(items):
        col, row = i % 3, i // 3
        add_card(s, Inches(0.6 + col * 4.2), Inches(1.7 + row * 2.45),
                 Inches(4.0), Inches(2.3), title=t, body=d, body_size=12)
    add_footer(s, SEC3, page, total)


def slide_airflow_arch(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Airflow architecture",
                  "Components and where tasks actually run")
    top = [
        ("Webserver", "Flask UI, REST API"),
        ("Scheduler", "parses DAGs, queues tasks"),
        ("Triggerer", "async sensors (deferrable)"),
    ]
    for i, (t, d) in enumerate(top):
        x = Inches(0.7 + i * 4.15)
        add_rect(s, x, Inches(1.8), Inches(3.9), Inches(1.2),
                 fill=WHITE, line=PRIMARY, line_width=2)
        add_text(s, x, Inches(1.85), Inches(3.9), Inches(0.5),
                 t, size=14, bold=True, color=PRIMARY,
                 align=PP_ALIGN.CENTER, font=FONT_HEAD)
        add_text(s, x, Inches(2.35), Inches(3.9), Inches(0.6),
                 d, size=11, color=INK_SOFT,
                 align=PP_ALIGN.CENTER, font=FONT_BODY)
    add_rect(s, Inches(4.85), Inches(3.4), Inches(3.6), Inches(0.9),
             fill=AMBER, line=AMBER)
    add_text(s, Inches(4.85), Inches(3.43), Inches(3.6), Inches(0.85),
             "Metadata DB (Postgres / MySQL)",
             size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER,
             valign=MSO_ANCHOR.MIDDLE, font=FONT_HEAD, no_margin=True)
    bottom = [
        ("LocalExecutor", "fork on the same host"),
        ("CeleryExecutor", "workers via Redis/RabbitMQ"),
        ("KubernetesExecutor", "one pod per task"),
    ]
    for i, (t, d) in enumerate(bottom):
        x = Inches(0.7 + i * 4.15)
        add_rect(s, x, Inches(4.7), Inches(3.9), Inches(1.3),
                 fill=CODE_BG, line=BORDER)
        add_text(s, x, Inches(4.8), Inches(3.9), Inches(0.5),
                 t, size=14, bold=True, color=INK,
                 align=PP_ALIGN.CENTER, font=FONT_HEAD)
        add_text(s, x, Inches(5.3), Inches(3.9), Inches(0.6),
                 d, size=11, color=INK_SOFT,
                 align=PP_ALIGN.CENTER, font=FONT_BODY)
    add_line(s, Inches(6.65), Inches(3.0), Inches(6.65), Inches(3.4),
             MUTED, width_pt=2)
    add_line(s, Inches(6.65), Inches(4.3), Inches(6.65), Inches(4.7),
             MUTED, width_pt=2, arrow=True)
    add_text(s, Inches(0.7), Inches(6.3), Inches(12), Inches(0.6),
             "Pick the executor based on your scale and infra: LocalExecutor "
             "for ≤ small team, KubernetesExecutor when you already run k8s.",
             size=12, italic=True, color=MUTED, align=PP_ALIGN.CENTER,
             font=FONT_BODY)
    add_footer(s, SEC3, page, total)


def slide_why_airflow(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Why Airflow for ML", "Strengths and limits")
    add_card(s, Inches(0.7), Inches(1.7), Inches(5.9), Inches(5.0),
             title="Where it shines", color=GREEN, body=[
                 "Heterogeneous: SQL + Python + Spark + bash in one DAG",
                 "Mature scheduler — backfills, SLAs, retries built in",
                 "Massive operator ecosystem (S3, GCS, BigQuery, dbt, Spark...)",
                 "Web UI for ops — non-engineers can re-trigger",
                 "Battle-tested at scale (Airbnb, Lyft, Stripe)",
             ], body_size=13)
    add_card(s, Inches(6.7), Inches(1.7), Inches(5.9), Inches(5.0),
             title="Where it strains", color=AMBER, body=[
                 "Not a streaming engine — minimum task latency ~seconds",
                 "DAGs as Python files = static; dynamics need TaskFlow / DynamicTaskMapping",
                 "Local pickling of XComs limits data passing — use object storage",
                 "Long-running tasks block worker slots (use deferrable/triggerer)",
                 "DAG parsing in scheduler can become a bottleneck",
             ], body_size=13)
    add_footer(s, SEC3, page, total)


def slide_dag_excerpt(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "ML pipeline DAG (excerpt)", "Hands-on")
    code = (
        'with DAG(\n'
        '    dag_id="ml_pipeline_income",\n'
        '    schedule="@weekly",\n'
        '    start_date=datetime(2026, 1, 1),\n'
        '    default_args={"retries": 2, "retry_delay": timedelta(minutes=5)},\n'
        '    tags=["mlops", "mlflow"],\n'
        ') as dag:\n\n'
        '    validate_data  = PythonOperator(task_id="validate_data",  python_callable=_validate)\n'
        '    train          = PythonOperator(task_id="train",          python_callable=_train)\n'
        '    evaluate       = PythonOperator(task_id="evaluate",       python_callable=_evaluate)\n'
        '    promote        = PythonOperator(task_id="promote",        python_callable=_promote)\n'
        '    reload_serving = PythonOperator(task_id="reload_serving", python_callable=_reload,\n'
        '                                    trigger_rule=TriggerRule.NONE_FAILED)\n'
        '    smoke_test     = PythonOperator(task_id="smoke_test",     python_callable=_smoke_test)\n\n'
        '    validate_data >> train >> evaluate >> promote >> reload_serving >> smoke_test'
    )
    add_code_block(s, Inches(0.7), Inches(1.7), Inches(12), Inches(4.7),
                   code, lang="python · ml_pipeline_dag.py")
    add_text(s, Inches(0.7), Inches(6.55), Inches(12), Inches(0.4),
             "XCom passes the run_id from train ➞ evaluate ➞ promote.  "
             "Heavy artifacts (the model itself) live in MLflow, not in XCom.",
             size=12, italic=True, color=MUTED, font=FONT_BODY)
    add_footer(s, SEC3, page, total)


def slide_integration_patterns(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Airflow + MLflow integration patterns", "Three flavors")
    cards = [
        ("1. PythonOperator wraps SDK",
         "Tasks call mlflow.start_run() in-process. Simplest; needs MLflow installed in worker."),
        ("2. KubernetesPodOperator + image",
         "Each task is a docker image with its own deps. Heavier but isolation is real."),
        ("3. Trigger external job",
         "Airflow only orchestrates; train job runs on SageMaker / Vertex / Databricks."),
    ]
    for i, (t, d) in enumerate(cards):
        add_card(s, Inches(0.7 + i * 4.15), Inches(1.7),
                 Inches(3.95), Inches(4.0), title=t, body=d)
    add_rect(s, Inches(0.7), Inches(6.0), Inches(12), Inches(0.9),
             fill=CODE_BG, line=BORDER)
    add_text_runs(s, Inches(0.9), Inches(6.1), Inches(11.7), Inches(0.7), [
        ("Rule of thumb:  ", {"bold": True, "color": INK}),
        ("Pattern 1 for small teams. Pattern 2 once you need different "
         "python/cuda/glibc per task. Pattern 3 if you already pay for a "
         "managed trainer.", {"color": INK_SOFT}),
    ], size=13, valign=MSO_ANCHOR.MIDDLE, no_margin=True)
    add_footer(s, SEC3, page, total)


# ---------- Section 4 — CI/CD -----------------------------------------------
SEC4 = "Part 4 · CI/CD for ML"

def slide_cicd_vocab(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "CI vs CT vs CD vs CD4ML", "Vocabulary")
    rows = [
        ["Term", "Trigger", "What runs", "Where MLflow + Airflow fits"],
        ["CI (continuous integration)", "git push",
         "lint, unit tests, data contract tests, build images",
         "GitHub Actions / GitLab — outside Airflow"],
        ["CT (continuous training)", "schedule · drift · manual",
         "validate → train → evaluate → register",
         "Airflow DAG; metrics + model in MLflow"],
        ["CD (continuous delivery)", "metric gate passes",
         "promote to @champion, redeploy / reload service",
         "MLflow Registry alias + service hot-reload"],
        ["CD4ML", "any of the above",
         "the whole loop, code + data + model treated as artifacts",
         "the umbrella term — Sato, Wider, Windheuser (2019)"],
    ]
    add_table(s, Inches(0.5), Inches(1.7), Inches(12.3), Inches(4.5),
              rows, col_widths=[Inches(2.7), Inches(2.5), Inches(3.6), Inches(3.5)])
    add_text(s, Inches(0.7), Inches(6.5), Inches(12), Inches(0.4),
             "Anti-pattern: calling everything 'CI/CD'. The dimensions are "
             "different — code, data, and model each need their own gate.",
             size=12, italic=True, color=AMBER_DARK,
             align=PP_ALIGN.CENTER, font=FONT_BODY)
    add_footer(s, SEC4, page, total)


def slide_ci_layers(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "CI for ML — what to test", "Three layers")
    cards = [
        ("Code tests", "Unit tests on transformers, model wrappers, scoring functions. Pytest, the usual."),
        ("Data contract tests", "Schema, ranges, null rates, label set. pandera / great_expectations / soda."),
        ("Pipeline smoke tests", "End-to-end on a tiny synthetic dataset. Catches breakage before the DAG burns 30 min."),
    ]
    for i, (t, d) in enumerate(cards):
        add_card(s, Inches(0.7 + i * 4.15), Inches(1.7),
                 Inches(3.95), Inches(3.6), title=t, body=d)
    code = (
        'steps:\n'
        '  - run: pip install -r demo-app/requirements.txt\n'
        '  - run: pytest demo-app/tests -q\n'
        '  - run: docker build -f demo-app/docker/Dockerfile.serve demo-app -t income-serve:${{ github.sha }}'
    )
    add_code_block(s, Inches(0.7), Inches(5.5), Inches(12), Inches(1.5),
                   code, lang=".github/workflows/ci.yml")
    add_footer(s, SEC4, page, total)


def slide_ct_triggers(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "When to retrain (CT triggers)", "Six decision rules")
    rules = [
        ("Schedule", "Cron-style. Simplest, cheapest, hardest to defend if data is stable for months."),
        ("New labelled data", "Trigger when N new rows arrive (sensor on the data warehouse)."),
        ("Data drift", "PSI / KS test on input features crosses threshold."),
        ("Concept drift", "Live metric (delayed labels) degrades. Hardest to detect."),
        ("Code change", "git push to main with model code path triggers a training DAG run."),
        ("Manual / on-demand", "Always keep a one-click retrain — for incident response."),
    ]
    for i, (t, d) in enumerate(rules):
        col, row = i % 3, i // 3
        add_card(s, Inches(0.6 + col * 4.2), Inches(1.7 + row * 2.4),
                 Inches(4.0), Inches(2.25), title=t, body=d, body_size=11)
    add_footer(s, SEC4, page, total)


def slide_deploy_patterns(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Deployment patterns", "How to safely roll out a new model")
    rows = [
        ["Pattern", "How", "Risk", "When to use"],
        ["Blue-green", "two services, swap @champion alias, restart",
         "low if health-check is honest", "every deploy by default"],
        ["Canary", "route 1–10 % of traffic to new version",
         "low — auto-rollback on metric dip", "user-facing services"],
        ["Shadow / dark", "send same input to both, compare offline",
         "zero (no user impact)", "high-stakes, regulated industries"],
        ["A/B test", "split on user_id; measure business KPI",
         "depends on KPI horizon", "when offline metrics ≠ revenue"],
        ["Multi-armed bandit", "dynamically reroute toward winner",
         "self-correcting, harder to reason", "many candidates, stable env"],
    ]
    add_table(s, Inches(0.5), Inches(1.7), Inches(12.3), Inches(4.5),
              rows, col_widths=[Inches(2.5), Inches(3.5), Inches(3.0), Inches(3.3)])
    add_text(s, Inches(0.7), Inches(6.5), Inches(12), Inches(0.4),
             "MLflow's alias model maps cleanly to blue-green and canary; for "
             "shadow / A-B you typically run two pyfunc.load_model calls "
             "behind a router.",
             size=12, italic=True, color=MUTED, align=PP_ALIGN.CENTER,
             font=FONT_BODY)
    add_footer(s, SEC4, page, total)


def slide_promotion(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Promotion workflow", "End-to-end gating")
    steps = [
        ("train", "log run + register version"),
        ("evaluate", "f1 ≥ floor AND ≥ champion + δ"),
        ("tag @challenger", "always"),
        ("tag @champion", "only if gate passes"),
        ("service /reload", "FastAPI hot-reload"),
    ]
    for i, (t, d) in enumerate(steps):
        x = Inches(0.4 + i * 2.6)
        y = Inches(2.2)
        add_rect(s, x, y, Inches(2.4), Inches(1.5),
                 fill=WHITE, line=PRIMARY, line_width=2)
        add_oval(s, x + Inches(1.0), y - Inches(0.35),
                 Inches(0.7), Inches(0.7), fill=PRIMARY, line=PRIMARY)
        add_text(s, x + Inches(1.0), y - Inches(0.32),
                 Inches(0.7), Inches(0.65),
                 str(i + 1), size=16, bold=True, color=WHITE,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
                 font=FONT_HEAD, no_margin=True)
        add_text(s, x + Inches(0.1), y + Inches(0.45),
                 Inches(2.2), Inches(0.4),
                 t, size=14, bold=True, color=INK,
                 align=PP_ALIGN.CENTER, font=FONT_HEAD)
        add_text(s, x + Inches(0.15), y + Inches(0.85),
                 Inches(2.1), Inches(0.6),
                 d, size=10, color=MUTED,
                 align=PP_ALIGN.CENTER, font=FONT_BODY)
        if i < len(steps) - 1:
            add_line(s, x + Inches(2.4), y + Inches(0.75),
                     x + Inches(2.6), y + Inches(0.75),
                     AMBER, width_pt=2, arrow=True)
    add_rect(s, Inches(5.5), Inches(4.5), Inches(4.5), Inches(1.0),
             fill=AMBER_LIGHT, line=AMBER)
    add_text(s, Inches(5.65), Inches(4.6), Inches(4.3), Inches(0.85),
             "If the gate fails: keep @champion unchanged, alert via "
             "Airflow's on_failure hook, link to the candidate run.",
             size=11, italic=True, color=AMBER_DARK, font=FONT_BODY,
             valign=MSO_ANCHOR.MIDDLE)
    add_text_runs(s, Inches(0.7), Inches(6.0), Inches(12), Inches(0.9), [
        ("Atomicity matters: ", {"bold": True, "color": INK}),
        ("set the alias only after the artifact is written; otherwise a race "
         "can leave @champion pointing to a half-uploaded model.",
         {"color": INK_SOFT}),
    ], size=12)
    add_footer(s, SEC4, page, total)


# ---------- Section 5 — Demo + dashboard -----------------------------------
SEC5 = "Part 5 · Demo application"

def slide_demo_overview(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Demo overview", "What we built")
    add_card(s, Inches(0.7), Inches(1.7), Inches(5.9), Inches(2.4),
             title="Problem", color=PRIMARY, body=[
                 "UCI Adult: predict income > 50k from 13 features",
                 "GradientBoostingClassifier in a sklearn Pipeline",
                 "Tabular, tiny, reproducible — plumbing matters more than the model",
             ])
    add_card(s, Inches(6.7), Inches(1.7), Inches(5.9), Inches(2.4),
             title="Pipeline", color=AMBER, body=[
                 "Airflow DAG: validate → train → evaluate → promote → reload → smoke",
                 "Promote on f1 ≥ 0.65  AND  f1 ≥ champion + 0.005",
                 "@challenger always; @champion only when gate passes",
             ])
    add_card(s, Inches(0.7), Inches(4.25), Inches(5.9), Inches(2.4),
             title="Stack", color=PRIMARY, body=[
                 "Postgres (MLflow + Airflow metadata + predictions)",
                 "MinIO as S3 for artifacts",
                 "MLflow 2.14, Airflow 2.9, FastAPI 0.111, Streamlit 1.36",
             ])
    add_card(s, Inches(6.7), Inches(4.25), Inches(5.9), Inches(2.4),
             title="Run it", color=AMBER, body=[
                 "cd demo-app/docker && docker compose up -d",
                 "Airflow :8080  ·  MLflow :5000  ·  API :8000  ·  Dashboard :8501",
                 "60 seconds from clone to first prediction (after image pulls)",
             ])
    add_footer(s, SEC5, page, total)


def slide_project_layout(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Project layout", "What lives where")
    code = (
        'demo-app/\n'
        '├── src/\n'
        '│   ├── train.py             # sklearn + MLflow log_model + signature\n'
        '│   ├── evaluate.py          # gate vs current @champion\n'
        '│   ├── register.py          # set_registered_model_alias\n'
        '│   ├── data_validation.py   # schema + simple PSI drift\n'
        '│   ├── serve.py             # FastAPI loading models:/...@champion\n'
        '│   ├── prediction_log.py    # Postgres prediction log\n'
        '│   └── dashboard.py         # Streamlit (predictions + history + retrain)\n'
        '├── dags/ml_pipeline_dag.py\n'
        '├── tests/{test_data.py,test_train.py}\n'
        '├── configs/params.yaml\n'
        '├── docker/{Dockerfile.train,Dockerfile.serve,Dockerfile.dashboard,docker-compose.yml}\n'
        '├── architecture.mermaid\n'
        '└── requirements.txt'
    )
    add_code_block(s, Inches(0.7), Inches(1.7), Inches(7.5), Inches(5.0),
                   code, lang="tree")
    add_text(s, Inches(8.5), Inches(1.7), Inches(4.4), Inches(0.4),
             "Separation of concerns", size=16, bold=True, color=INK,
             font=FONT_HEAD)
    add_bullets(s, Inches(8.5), Inches(2.15), Inches(4.4), Inches(4.5), [
        "src/ — pure Python, no Airflow imports",
        "dags/ — thin wrappers calling src/",
        "tests/ — runnable in CI without docker / network",
        "configs/ — single source of truth for params",
        "docker/ — only thing that knows port numbers",
    ], size=12, line_spacing=8)
    add_footer(s, SEC5, page, total)


def slide_train_highlights(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "src/train.py highlights", "What's worth pointing at")
    code = (
        'pre = ColumnTransformer([\n'
        '    ("num", Pipeline([("imp", SimpleImputer("median")), ("sc", StandardScaler())]), NUM_COLS),\n'
        '    ("cat", Pipeline([("imp", SimpleImputer("most_frequent")),\n'
        '                      ("oh",  OneHotEncoder(handle_unknown="ignore"))]),  CAT_COLS),\n'
        '])\n'
        'pipe = Pipeline([("preprocess", pre), ("clf", GradientBoostingClassifier(**params))])\n\n'
        'with mlflow.start_run(run_name=run_name) as run:\n'
        '    mlflow.log_params(params); pipe.fit(X_tr, y_tr)\n'
        '    metrics = {"f1": f1_score(y_te, pipe.predict(X_te)), ... }\n'
        '    mlflow.log_metrics(metrics)\n\n'
        '    sig = infer_signature(X_tr.head(5), pipe.predict(X_tr.head(5)))\n'
        '    mlflow.sklearn.log_model(pipe, "model", signature=sig,\n'
        '        input_example=X_tr.head(2), registered_model_name="income-classifier")\n'
        '    return run.info.run_id'
    )
    add_code_block(s, Inches(0.5), Inches(1.7), Inches(12.4), Inches(4.7),
                   code, lang="python")
    add_text_runs(s, Inches(0.7), Inches(6.5), Inches(12), Inches(0.4), [
        ("Three things to look for: ", {"bold": True, "color": INK}),
        ("(1) the entire preprocess+model is one Pipeline so .predict() runs "
         "the same transforms in production; (2) signature comes from "
         "training data, not handwritten; (3) we return run_id so the next "
         "Airflow task knows what to evaluate.",
         {"color": INK_SOFT}),
    ], size=11)
    add_footer(s, SEC5, page, total)


def slide_dag_steps(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "DAG step-by-step", "What each task does")
    tasks = [
        ("1", "validate_data", "Pull fresh CSV; assert schema, ranges, null rate, label set. Block on failure."),
        ("2", "train", "Fit pipeline; log params, metrics, model + signature; push run_id to XCom."),
        ("3", "evaluate", "Compare candidate f1 vs @champion's logged f1; emit decision JSON."),
        ("4", "promote", "Always tag @challenger; tag @champion only if gate passes."),
        ("5", "reload_serving", "POST /reload to FastAPI so it picks up the new alias resolution."),
        ("6", "smoke_test", "Send a known sample, assert 200 + plausible prediction."),
    ]
    for i, (n, t, d) in enumerate(tasks):
        col, row = i % 2, i // 2
        x = Inches(0.6 + col * 6.2)
        y = Inches(1.7 + row * 1.65)
        w, h = Inches(6.0), Inches(1.55)
        add_rect(s, x, y, w, h, fill=WHITE, line=BORDER, line_width=1)
        add_oval(s, x + Inches(0.15), y + Inches(0.2),
                 Inches(0.95), Inches(0.95),
                 fill=PRIMARY, line=PRIMARY)
        add_text(s, x + Inches(0.15), y + Inches(0.22),
                 Inches(0.95), Inches(0.92),
                 n, size=26, bold=True, color=WHITE,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
                 font=FONT_HEAD, no_margin=True)
        add_text(s, x + Inches(1.25), y + Inches(0.18),
                 Inches(4.65), Inches(0.45),
                 t, size=14, bold=True, color=INK, font=FONT_MONO)
        add_text(s, x + Inches(1.25), y + Inches(0.6),
                 Inches(4.65), Inches(0.95),
                 d, size=11, color=INK_SOFT, font=FONT_BODY)
    add_footer(s, SEC5, page, total)


def slide_serve_code(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Serving from the Registry", "src/serve.py")
    code = (
        'app = FastAPI(title="Income classifier", version="1.0")\n'
        '_model = None; _model_version = None\n\n'
        'def _load_model():\n'
        '    global _model, _model_version\n'
        '    _model = mlflow.pyfunc.load_model(f"models:/{NAME}@{ALIAS}")\n'
        '    _model_version = MlflowClient().get_model_version_by_alias(NAME, ALIAS).version\n\n'
        '@app.on_event("startup")\n'
        'def startup():  init_schema(); _load_model()\n\n'
        '@app.post("/reload")               # called by Airflow after promotion\n'
        'def reload(): _load_model(); return {"reloaded": True, "version": _model_version}\n\n'
        '@app.post("/predict")\n'
        'def predict(req: IncomeRequest):\n'
        '    df = pd.DataFrame([req.model_dump()])\n'
        '    pred = int(_model.predict(df)[0])\n'
        '    log_prediction(model_name=NAME, model_version=_model_version,\n'
        '                   features=req.model_dump(), prediction=pred)\n'
        '    return {"income_gt_50k": bool(pred), "model_version": _model_version}'
    )
    add_code_block(s, Inches(0.5), Inches(1.7), Inches(12.4), Inches(4.7),
                   code, lang="python")
    add_text(s, Inches(0.7), Inches(6.55), Inches(12), Inches(0.4),
             "Every prediction is logged to Postgres so the dashboard can "
             "render hourly volume, positive rate, drift.",
             size=12, italic=True, color=MUTED, font=FONT_BODY)
    add_footer(s, SEC5, page, total)


def slide_pred_log(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Logging every prediction", "src/prediction_log.py")
    add_text(s, Inches(0.7), Inches(1.65), Inches(12), Inches(0.5),
             "The predictor writes every /predict to Postgres. Cheap, "
             "queryable, and reused by the dashboard.",
             size=14, color=INK_SOFT, font=FONT_BODY)
    code = (
        'CREATE TABLE predictions (\n'
        '    id            BIGSERIAL PRIMARY KEY,\n'
        '    ts            TIMESTAMPTZ NOT NULL DEFAULT now(),\n'
        '    model_name    TEXT        NOT NULL,\n'
        '    model_version TEXT        NOT NULL,\n'
        '    features      JSONB       NOT NULL,\n'
        '    prediction    INTEGER     NOT NULL,\n'
        '    proba         DOUBLE PRECISION,\n'
        '    latency_ms    INTEGER\n'
        ');\n'
        'CREATE INDEX predictions_ts_idx       ON predictions (ts);\n'
        'CREATE INDEX predictions_version_idx  ON predictions (model_version);'
    )
    add_code_block(s, Inches(0.7), Inches(2.25), Inches(12), Inches(4.2),
                   code, lang="sql · table")
    add_text(s, Inches(0.7), Inches(6.55), Inches(12), Inches(0.4),
             "features as JSONB → no schema migration when the model gains/"
             "loses columns. ts + model_version indexes make filters instant.",
             size=12, italic=True, color=MUTED, font=FONT_BODY)
    add_footer(s, SEC5, page, total)


def slide_dashboard_overview(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Operator dashboard", "Streamlit on :8501")
    add_text(s, Inches(0.7), Inches(1.65), Inches(12), Inches(0.55),
             "Three pages, fed by MLflow + the predictions table + the "
             "Airflow REST API. All three signals — model, data, traffic — "
             "visible in one place.",
             size=14, color=INK_SOFT, font=FONT_BODY)
    cards = [
        ("Predictions",
         "Recent /predict calls with version + time-window filters. Hourly volume + positive-rate charts. Sample table."),
        ("Model history",
         "MLflow runs over time; metric-by-metric plots; registered versions and aliases; mean-probability drift per version."),
        ("Retrain",
         "One-click trigger of the Airflow DAG via REST API + status of the last 20 runs. The escape hatch when the gate auto-rolled back."),
    ]
    for i, (t, d) in enumerate(cards):
        add_card(s, Inches(0.7 + i * 4.15), Inches(2.45),
                 Inches(3.95), Inches(4.0), title=t, body=d)
    add_text(s, Inches(0.7), Inches(6.6), Inches(12), Inches(0.4),
             "The dashboard is a thin client: no business logic of its own — "
             "it just renders state from the systems below.",
             size=12, italic=True, color=MUTED, align=PP_ALIGN.CENTER,
             font=FONT_BODY)
    add_footer(s, SEC5, page, total)


def slide_dashboard_mockup(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Dashboard layout", "Wireframe")
    # frame
    add_rect(s, Inches(0.7), Inches(1.65), Inches(12), Inches(5.3),
             fill=WHITE, line=BORDER)
    add_rect(s, Inches(0.7), Inches(1.65), Inches(12), Inches(0.7),
             fill=BG_DARK, line=BG_DARK)
    add_text(s, Inches(0.95), Inches(1.7), Inches(7), Inches(0.6),
             "Income classifier — MLOps dashboard",
             size=14, bold=True, color=WHITE, font=FONT_HEAD,
             valign=MSO_ANCHOR.MIDDLE, no_margin=True)
    tiles = [("@champion", "v3"), ("f1", "0.713"), ("Predictions / 24h", "1,284")]
    for i, (t, v) in enumerate(tiles):
        x = Inches(7.6 + i * 1.6)
        add_rect(s, x, Inches(1.75), Inches(1.55), Inches(0.5),
                 fill=BG_DARK_ALT, line=BG_DARK_ALT)
        add_text(s, x + Inches(0.05), Inches(1.75),
                 Inches(1.5), Inches(0.18),
                 t, size=8, color=SLATE_94, font=FONT_BODY,
                 valign=MSO_ANCHOR.MIDDLE, no_margin=True)
        add_text(s, x + Inches(0.05), Inches(1.93),
                 Inches(1.5), Inches(0.3),
                 v, size=14, bold=True, color=AMBER, font=FONT_HEAD,
                 valign=MSO_ANCHOR.MIDDLE, no_margin=True)
    # sidebar
    add_rect(s, Inches(0.7), Inches(2.35), Inches(1.8), Inches(4.6),
             fill=CODE_BG, line=BORDER)
    for i, label in enumerate(["Predictions", "Model history", "Retrain"]):
        sel = (i == 0)
        add_rect(s, Inches(0.85), Inches(2.55 + i * 0.55),
                 Inches(1.5), Inches(0.4),
                 fill=PRIMARY if sel else WHITE,
                 line=PRIMARY if sel else BORDER, line_width=1)
        add_text(s, Inches(0.95), Inches(2.55 + i * 0.55),
                 Inches(1.4), Inches(0.4),
                 label, size=11, bold=sel,
                 color=WHITE if sel else INK,
                 font=FONT_BODY, valign=MSO_ANCHOR.MIDDLE, no_margin=True)
    # bar chart placeholder
    add_rect(s, Inches(2.7), Inches(2.55), Inches(4.7), Inches(1.95),
             fill=CODE_BG, line=BORDER)
    add_text(s, Inches(2.85), Inches(2.6), Inches(4.4), Inches(0.3),
             "Predictions per hour", size=11, bold=True, color=INK,
             font=FONT_HEAD)
    bars = [0.6, 0.8, 0.45, 1.0, 0.7, 0.9, 0.5, 0.85, 0.75, 1.1, 0.95, 0.8]
    bw, gap = 0.32, 0.05
    for i, hv in enumerate(bars):
        add_rect(s,
                 Inches(2.95 + i * (bw + gap)),
                 Inches(4.45 - hv * 0.95),
                 Inches(bw), Inches(hv * 0.95),
                 fill=PRIMARY, line=PRIMARY)
    # line chart placeholder
    add_rect(s, Inches(7.6), Inches(2.55), Inches(4.95), Inches(1.95),
             fill=CODE_BG, line=BORDER)
    add_text(s, Inches(7.75), Inches(2.6), Inches(4.7), Inches(0.3),
             "Positive rate (income > 50k)", size=11, bold=True, color=INK,
             font=FONT_HEAD)
    pts = [0.65, 0.7, 0.62, 0.74, 0.71, 0.68, 0.78, 0.76]
    for i in range(1, len(pts)):
        x1 = Inches(7.85 + (i - 1) * 0.55)
        x2 = Inches(7.85 + i * 0.55)
        y1 = Inches(4.4 - pts[i - 1] * 1.6)
        y2 = Inches(4.4 - pts[i] * 1.6)
        add_line(s, x1, y1, x2, y2, AMBER, width_pt=2)
    # sample table
    add_rect(s, Inches(2.7), Inches(4.65), Inches(9.85), Inches(2.2),
             fill=WHITE, line=BORDER)
    add_text(s, Inches(2.85), Inches(4.7), Inches(9.6), Inches(0.3),
             "Sample · last 50 predictions", size=11, bold=True, color=INK,
             font=FONT_HEAD)
    add_rect(s, Inches(2.85), Inches(5.05), Inches(9.55), Inches(0.3),
             fill=BG_DARK_ALT, line=BG_DARK_ALT)
    cols = ["ts", "model_version", "prediction", "proba", "latency_ms"]
    for i, c in enumerate(cols):
        add_text(s, Inches(2.95 + i * 1.9), Inches(5.05),
                 Inches(1.85), Inches(0.3),
                 c, size=9, bold=True, color=WHITE, font=FONT_MONO,
                 valign=MSO_ANCHOR.MIDDLE, no_margin=True)
    sample_rows = [
        ["12:00", "v3", "0", "0.500", "5"],
        ["12:01", "v3", "1", "0.570", "6"],
        ["12:02", "v3", "0", "0.640", "7"],
        ["12:03", "v3", "1", "0.710", "8"],
    ]
    for r, row in enumerate(sample_rows):
        y = Inches(5.4 + r * 0.34)
        if r % 2:
            add_rect(s, Inches(2.85), y, Inches(9.55), Inches(0.32),
                     fill=CODE_BG, line=CODE_BG)
        for i, v in enumerate(row):
            add_text(s, Inches(2.95 + i * 1.9), y,
                     Inches(1.85), Inches(0.32),
                     v, size=9, color=INK_SOFT, font=FONT_MONO,
                     valign=MSO_ANCHOR.MIDDLE, no_margin=True)
    add_footer(s, SEC5, page, total)


def slide_dashboard_retrain(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Retrain trigger from the dashboard", "src/dashboard.py")
    code = (
        'if st.button("🔁 Trigger DAG run", type="primary"):\n'
        '    r = requests.post(\n'
        '        f"{AIRFLOW_URL}/api/v1/dags/{DAG_ID}/dagRuns",\n'
        '        json={"conf": {"note": note}},\n'
        '        auth=(AIRFLOW_USER, AIRFLOW_PASS),\n'
        '        timeout=10,\n'
        '    )\n'
        '    if r.status_code in (200, 201):\n'
        '        st.success(f"Triggered: {r.json().get(\'dag_run_id\')}")\n'
        '    else:\n'
        '        st.error(f"Airflow returned {r.status_code}: {r.text[:300]}")'
    )
    add_code_block(s, Inches(0.7), Inches(1.7), Inches(12), Inches(4.4),
                   code, lang="python · streamlit")
    add_text_runs(s, Inches(0.7), Inches(6.25), Inches(12), Inches(0.7), [
        ("Why a UI button at all? ", {"bold": True, "color": INK}),
        ("Auto-retrain handles the steady state, but operators need an escape "
         "hatch when something looks off. The same REST endpoint is also "
         "called by Prometheus alerts and CI hooks.",
         {"color": INK_SOFT}),
    ], size=12)
    add_footer(s, SEC5, page, total)


# ---------- Framework choice (sub-section of demo) -------------------------
SEC_FX = "Part 5 · Framework choice"

def slide_framework_overview(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Framework is a leaf", "sklearn · PyTorch · TensorFlow")
    add_text(s, Inches(0.7), Inches(1.65), Inches(12), Inches(0.55),
             "The DAG, registry, alias promotion, FastAPI loader, predictions "
             "table and dashboard don't move. Only the training cell does.",
             size=14, color=INK_SOFT, font=FONT_BODY)
    rows = [
        ["Concern", "sklearn", "PyTorch", "TensorFlow"],
        ["Log model",
         "mlflow.sklearn.log_model(pipe)",
         "mlflow.pytorch.log_model(model)\n(state_dict + class)",
         "mlflow.tensorflow.log_model(model)\n(SavedModel)"],
        ["Autolog",
         "covers everything",
         "Lightning only;\nplain torch logs manually",
         "Keras model.fit hooks cleanly"],
        ["Signature",
         "infer_signature on DataFrame",
         "wrap in pyfunc;\nnumpy/tensor sample",
         "SavedModel signature_def native"],
        ["Loading at serve",
         "models:/...@champion → pipe.predict",
         "models:/...@champion → pyfunc.predict",
         "models:/...@champion → pyfunc.predict"],
    ]
    add_table(s, Inches(0.4), Inches(2.4), Inches(12.5), Inches(3.5),
              rows, col_widths=[Inches(2.2), Inches(3.0), Inches(3.6), Inches(3.7)])
    add_rect(s, Inches(0.7), Inches(6.1), Inches(12), Inches(0.85),
             fill=CODE_BG, line=BORDER)
    add_text_runs(s, Inches(0.9), Inches(6.15), Inches(11.7), Inches(0.75), [
        ("The unifying abstraction:  ", {"bold": True, "color": INK}),
        ("mlflow.pyfunc.load_model() returns a thing with a .predict(df) "
         "method regardless of which framework is underneath. serve.py "
         "doesn't care — and shouldn't.",
         {"color": INK_SOFT, "font": FONT_BODY}),
    ], size=12, valign=MSO_ANCHOR.MIDDLE, no_margin=True)
    add_footer(s, SEC_FX, page, total)


def slide_framework_repro(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Reproducibility, per framework",
                  "Six-line spell vs. one-liner")
    sk = (
        '# sklearn — one knob covers (almost) everything\n'
        'GradientBoostingClassifier(\n'
        '    random_state=42,\n'
        ')\n'
        'train_test_split(..., random_state=42)'
    )
    pt = (
        '# PyTorch — six lines, plus loader + worker\n'
        'random.seed(s); np.random.seed(s)\n'
        'torch.manual_seed(s)\n'
        'torch.cuda.manual_seed_all(s)\n'
        'torch.backends.cudnn.deterministic = True\n'
        'torch.backends.cudnn.benchmark     = False\n'
        '# DataLoader: pass generator=g + worker_init_fn=f'
    )
    tf = (
        '# TensorFlow — two lines (TF 2.10+)\n'
        'tf.keras.utils.set_random_seed(s)\n'
        'tf.config.experimental.enable_op_determinism()\n\n'
        '# (older TF needed: PYTHONHASHSEED=0,\n'
        '#  tf.random.set_seed, np.random.seed, etc.)'
    )
    add_code_block(s, Inches(0.5), Inches(1.8), Inches(4.1), Inches(2.3),
                   sk, lang="sklearn")
    add_code_block(s, Inches(4.7), Inches(1.8), Inches(4.1), Inches(2.3),
                   pt, lang="pytorch")
    add_code_block(s, Inches(8.9), Inches(1.8), Inches(3.9), Inches(2.3),
                   tf, lang="tensorflow")

    add_card(s, Inches(0.5), Inches(4.3), Inches(12.3), Inches(2.4),
             title="Why it matters", color=AMBER, body=[
                 "Promotion gate compares metrics across runs — non-determinism makes the gate noise-driven, not skill-driven",
                 "Auditors ask: \"can you regenerate v17 from the commit?\" The answer better be yes",
                 "Set the seed at the top of train.py / train_torch.py, log it as a param, and document it in the model card",
                 "GPU non-determinism (cudnn benchmark, atomics) is real — the cudnn flags above are the price of repeatability",
             ], body_size=12)
    add_footer(s, SEC_FX, page, total)


def slide_framework_serving(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Container and serving decisions",
                  "Where the framework actually changes the architecture")
    rows = [
        ["Profile", "Image base / size", "Trainer", "Server"],
        ["sklearn / small CPU model",
         "python:3.11-slim · ~150 MB",
         "PythonOperator in Airflow worker",
         "FastAPI in-process — milliseconds"],
        ["PyTorch / TF, small, CPU",
         "pytorch/pytorch CPU · ~1 GB\n· tensorflow/tensorflow · ~600 MB",
         "PythonOperator (still fine)",
         "FastAPI + torch.inference_mode() / model.predict — tens of ms"],
        ["GPU, single-node",
         "nvidia/cuda + pip install · 4-6 GB",
         "KubernetesPodOperator with GPU node selector",
         "FastAPI on GPU pod, OR sidecar (TorchServe / Triton / TF Serving)"],
        ["Distributed training",
         "same image, multi-pod",
         "torchrun (DDP) / tf.distribute.MultiWorkerMirroredStrategy\nlauncher pod, MLflow log from rank 0",
         "unchanged — serving is independent of training topology"],
        ["Edge / mobile",
         "ONNX runtime · ~50 MB",
         "any of the above; export to ONNX after training",
         "FastAPI + onnxruntime, OR on-device"],
    ]
    add_table(s, Inches(0.4), Inches(1.7), Inches(12.5), Inches(4.5),
              rows, col_widths=[Inches(2.4), Inches(3.0), Inches(3.4), Inches(3.7)])
    add_text(s, Inches(0.7), Inches(6.4), Inches(12), Inches(0.5),
             "Rule of thumb: separate trainer image from server image once "
             "they have different deps. The server doesn't need CUDA dev "
             "tools; the trainer doesn't need uvicorn.",
             size=12, italic=True, color=MUTED,
             align=PP_ALIGN.CENTER, font=FONT_BODY)
    add_footer(s, SEC_FX, page, total)


def slide_framework_choice(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "When to pick what", "Concrete defaults for tabular ML")
    cards = [
        ("sklearn (default)",
         "Tabular, < 10⁶ rows, no GPU. Pipeline + GradientBoostingClassifier "
         "or HistGradientBoosting. The fastest path from idea to a Registry "
         "version. Demo's baseline.",
         PRIMARY),
        ("PyTorch — tabular MLP",
         "When sklearn's gradient boosting plateaus AND you want embeddings, "
         "categorical interaction layers, or to share the architecture with "
         "a non-tabular task. See src/train_torch.py — same MLflow contract.",
         AMBER),
        ("TensorFlow / Keras",
         "Pick if your team already lives in TF, you need TPU, or you're "
         "deploying to Vertex/SageMaker endpoints that prefer SavedModel. "
         "Keras model.fit + autolog is the cleanest training loop.",
         PRIMARY),
        ("Hugging Face on PyTorch",
         "Vision + NLP foundation models. Fine-tune via Trainer; log via "
         "mlflow.transformers.log_model. Default 2025 choice for anything "
         "with text or images.",
         AMBER),
        ("XGBoost / LightGBM",
         "Tabular, when you need every basis point of accuracy. mlflow.xgboost "
         "and mlflow.lightgbm flavors exist; same DAG.",
         PRIMARY),
        ("ONNX (cross-framework)",
         "Train in PyTorch/TF, export to ONNX for portable serving. Use when "
         "the training and serving teams have different constraints — runtime "
         "becomes the lingua franca.",
         AMBER),
    ]
    for i, (t, d, color) in enumerate(cards):
        col, row = i % 3, i // 3
        add_card(s, Inches(0.5 + col * 4.27), Inches(1.7 + row * 2.45),
                 Inches(4.1), Inches(2.3),
                 title=t, body=d, color=color, body_size=11)
    add_footer(s, SEC_FX, page, total)


# ---------- Section 6 — Dockerization --------------------------------------
SEC6 = "Part 6 · Dockerization"

def slide_when_to_dockerize(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "When to dockerize", "Decision matrix")
    rows = [
        ["Situation", "Dockerize?", "Why"],
        ["Solo notebook on your laptop",
         {"text": "No", "opts": {"bold": True, "color": RED}},
         "venv is faster, no orchestration upside"],
        ["≥ 2 people share the pipeline",
         {"text": "Yes", "opts": {"bold": True, "color": GREEN}},
         "deterministic env beats works-on-my-machine"],
        ["Different python / cuda / glibc per task",
         {"text": "Yes", "opts": {"bold": True, "color": GREEN}},
         "isolation, multiple base images"],
        ["Already on managed (SageMaker / Vertex)",
         {"text": "Optional", "opts": {"bold": True, "color": AMBER_DARK}},
         "platform handles env; only dockerize for custom system libs"],
        ["Target Kubernetes",
         {"text": "Yes", "opts": {"bold": True, "color": GREEN}},
         "container is the unit of scheduling"],
        ["Audited / regulated industry",
         {"text": "Yes", "opts": {"bold": True, "color": GREEN}},
         "image digest = reproducible artifact for audit"],
        ["Cold-start-sensitive serverless (< 1 s)",
         {"text": "Carefully", "opts": {"bold": True, "color": AMBER_DARK}},
         "container cold start can dwarf inference"],
    ]
    add_table(s, Inches(0.5), Inches(1.7), Inches(12.3), Inches(4.5),
              rows, col_widths=[Inches(4.5), Inches(1.8), Inches(6.0)])
    add_text(s, Inches(0.7), Inches(6.5), Inches(12), Inches(0.4),
             "Default for any team production system: yes. The exception list is short.",
             size=13, bold=True, italic=True, color=AMBER_DARK,
             align=PP_ALIGN.CENTER, font=FONT_BODY)
    add_footer(s, SEC6, page, total)


def slide_compose_stack(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "The compose stack", "docker-compose.yml at a glance")
    services = [
        ("postgres",   "MLflow backend + Airflow + predictions",  AMBER),
        ("minio",      "S3-compatible artifact store",            AMBER),
        ("minio-init", "creates the mlflow bucket once",          MUTED),
        ("mlflow",     "tracking server + Registry",              PRIMARY),
        ("airflow",    "standalone webserver+scheduler+triggerer", PRIMARY),
        ("predictor",  "FastAPI loading models:/...@champion",    PRIMARY),
        ("dashboard",  "Streamlit on :8501",                      PRIMARY),
    ]
    for i, (t, d, color) in enumerate(services):
        col, row = i % 4, i // 4
        x = Inches(0.4 + col * 3.2)
        y = Inches(1.7 + row * 1.95)
        add_rect(s, x, y, Inches(3.0), Inches(1.8),
                 fill=WHITE, line=color, line_width=2)
        add_rect(s, x, y, Inches(3.0), Inches(0.4),
                 fill=color, line=color)
        add_text(s, x + Inches(0.1), y + Inches(0.02),
                 Inches(2.8), Inches(0.36),
                 t, size=12, bold=True, color=WHITE, font=FONT_MONO,
                 valign=MSO_ANCHOR.MIDDLE, no_margin=True)
        add_text(s, x + Inches(0.2), y + Inches(0.5),
                 Inches(2.6), Inches(1.3),
                 d, size=11, color=INK_SOFT, font=FONT_BODY)
    code = (
        'docker compose up -d   #  postgres ✓  minio ✓  mlflow ✓  airflow ✓  predictor ✓  dashboard ✓\n'
        'docker compose logs -f airflow   # follow the DAG runs'
    )
    add_code_block(s, Inches(0.5), Inches(5.85), Inches(12.3), Inches(1.05),
                   code, lang="shell")
    add_footer(s, SEC6, page, total)


def slide_compose_to_k8s(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "From compose to production", "What changes on Kubernetes")
    rows = [
        ["Concern", "docker-compose (demo)", "Kubernetes (prod)"],
        ["Deploys", "compose up", "Helm charts (mlflow + airflow community charts)"],
        ["Storage", "named volumes", "PersistentVolumeClaims, RDS / Cloud SQL, S3"],
        ["Secrets", "env vars in YAML", "Sealed Secrets / External Secrets Operator"],
        ["Auth", "none", "OIDC behind Ingress + RBAC on namespaces"],
        ["Airflow executor", "LocalExecutor", "KubernetesExecutor — one pod per task"],
        ["Service deploy", "compose restart", "rolling update via Deployment + readiness probe"],
        ["Observability", "docker logs", "Prometheus + Loki + Grafana + Sentry"],
        ["Cost control", "n/a", "HPA on predictor; spot nodes for training"],
    ]
    add_table(s, Inches(0.5), Inches(1.7), Inches(12.3), Inches(4.7),
              rows, col_widths=[Inches(3.0), Inches(4.3), Inches(5.0)])
    add_text(s, Inches(0.7), Inches(6.6), Inches(12), Inches(0.4),
             "Don't skip helm — both projects ship official(-ish) charts. "
             "Hand-rolled YAML for these stacks is technical debt.",
             size=12, italic=True, color=AMBER_DARK,
             align=PP_ALIGN.CENTER, font=FONT_BODY)
    add_footer(s, SEC6, page, total)


# ---------- Section 7 — Alternatives ---------------------------------------
SEC7 = "Part 7 · Alternatives & selection"

def slide_tracking_alts(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Tracking alternatives", "Same job, different sweet spots")
    rows = [
        ["Tool", "Hosting", "Strength", "Watch out for"],
        ["MLflow", "OSS, self-host or managed (Databricks)",
         "open, integrates everywhere, includes Registry",
         "UI is functional, not beautiful"],
        ["Weights & Biases", "managed (paid above free tier)",
         "best-in-class UI, dashboards, sweeps",
         "vendor lock-in; cost at scale"],
        ["Neptune.ai", "managed",
         "great metadata model, fast UI, model registry",
         "smaller ecosystem"],
        ["Comet.ml", "managed",
         "experiment + production monitoring in one pane",
         "smaller community"],
        ["ClearML", "OSS + managed",
         "full MLOps suite (orchestration too), pipelines",
         "larger surface to learn"],
        ["DVC + Studio", "OSS (git-based) + managed UI",
         "git-native data + model versioning",
         "less of a 'tracking server' mental model"],
        ["TensorBoard", "OSS, file-based",
         "deep RL / DL workflows, ubiquitous",
         "no registry, no team features"],
    ]
    add_table(s, Inches(0.4), Inches(1.7), Inches(12.5), Inches(5.0),
              rows, col_widths=[Inches(2.0), Inches(2.7), Inches(4.4), Inches(3.4)])
    add_footer(s, SEC7, page, total)


def slide_orchestrator_alts(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Orchestrator alternatives", "Where Airflow has competition")
    rows = [
        ["Tool", "Style", "Why pick it over Airflow"],
        ["Prefect", "DAG via Python decorators (flows + tasks)",
         "modern UX, dynamic DAGs natural, hybrid execution"],
        ["Dagster", "asset-oriented (models = assets)",
         "data-aware, type-checked, lineage is first-class"],
        ["Argo Workflows", "k8s-native YAML / Python SDK",
         "you already live on k8s and want pod-per-step"],
        ["Kubeflow Pipelines", "k8s-native, ML-specific",
         "if you've committed to Kubeflow as your platform"],
        ["Metaflow (Netflix)", "Python decorator + step",
         "heavy data scientist focus, AWS-native by default"],
        ["Flyte", "k8s-native, typed",
         "strongly-typed pipelines, recursive subworkflows"],
        ["Temporal", "workflow engine (durable execution)",
         "long-running stateful workflows, not specifically ML"],
    ]
    add_table(s, Inches(0.5), Inches(1.7), Inches(12.3), Inches(4.7),
              rows, col_widths=[Inches(2.5), Inches(4.0), Inches(5.8)])
    add_text(s, Inches(0.7), Inches(6.5), Inches(12), Inches(0.4),
             "Asset-oriented (Dagster) and decorator-based (Prefect) are the "
             "most common 2024+ migrations from Airflow. K8s-shops drift "
             "toward Argo / Flyte.",
             size=12, italic=True, color=MUTED, align=PP_ALIGN.CENTER,
             font=FONT_BODY)
    add_footer(s, SEC7, page, total)


def slide_e2e_platforms(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "End-to-end platforms",
                  "When you'd skip MLflow + Airflow entirely")
    cards = [
        ("AWS SageMaker",  "Pipelines + Experiments + Model Registry + Endpoints, all native. Pick if you're deeply AWS, want zero infra ops."),
        ("Vertex AI (GCP)", "Pipelines (KFP under the hood) + Experiments + Model Registry. Pick if BigQuery is your warehouse."),
        ("Azure ML",       "Pipelines + Registry + Endpoints. Pick if you have an Azure-only mandate."),
        ("Databricks",     "Lakehouse + MLflow (managed) + Workflows. Pick if Spark + Delta is already your warehouse."),
        ("Kubeflow",       "Open-source on k8s; pipelines + KServe + Katib. Pick if k8s is your platform and you want OSS top-to-bottom."),
        ("ZenML",          "Stack-abstraction over MLflow / Kubeflow / Airflow. Pick if you want to stay multi-cloud and hide infra differences."),
    ]
    for i, (t, d) in enumerate(cards):
        col, row = i % 3, i // 3
        color = PRIMARY if row == 0 else AMBER
        add_card(s, Inches(0.5 + col * 4.27), Inches(1.7 + row * 2.45),
                 Inches(4.1), Inches(2.3),
                 title=t, body=d, color=color, body_size=11)
    add_footer(s, SEC7, page, total)


def slide_criteria(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Selection criteria framework", "Score these eight axes")
    axes = [
        ("Team size", "1 vs 5 vs 50 changes everything"),
        ("Cloud commitment", "single-cloud → managed; multi → OSS"),
        ("Compliance / audit", "regulated → on-prem OSS often forced"),
        ("Existing infra", "k8s shop → k8s-native; warehouse → platform"),
        ("Budget", "$0 → MLflow + Airflow; $$$ → managed"),
        ("Latency / throughput", "real-time → managed; batch → flexible"),
        ("Data gravity", "where the warehouse is dictates everything"),
        ("Skill profile", "data eng vs ML eng vs scientists"),
    ]
    for i, (t, d) in enumerate(axes):
        col, row = i % 4, i // 4
        x = Inches(0.5 + col * 3.2)
        y = Inches(1.7 + row * 2.5)
        add_rect(s, x, y, Inches(3.0), Inches(2.3),
                 fill=WHITE, line=BORDER, line_width=1)
        add_rect(s, x, y, Inches(3.0), Inches(0.5),
                 fill=PRIMARY, line=PRIMARY)
        add_text(s, x + Inches(0.15), y + Inches(0.05),
                 Inches(2.7), Inches(0.4),
                 f"{i + 1}. {t}", size=13, bold=True, color=WHITE,
                 font=FONT_HEAD, valign=MSO_ANCHOR.MIDDLE, no_margin=True)
        add_text(s, x + Inches(0.2), y + Inches(0.65),
                 Inches(2.6), Inches(1.5),
                 d, size=12, color=INK_SOFT, font=FONT_BODY)
    add_footer(s, SEC7, page, total)


def slide_decision_tree(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Quick decision tree", "What to choose, when")
    add_rect(s, Inches(5.0), Inches(1.7), Inches(3.4), Inches(0.7),
             fill=AMBER, line=AMBER)
    add_text(s, Inches(5.05), Inches(1.73), Inches(3.3), Inches(0.65),
             "Are you on a single cloud and OK with vendor lock?",
             size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER,
             valign=MSO_ANCHOR.MIDDLE, font=FONT_HEAD, no_margin=True)
    add_line(s, Inches(6.0), Inches(2.4), Inches(4.5), Inches(3.0),
             MUTED, width_pt=2, arrow=True)
    add_text(s, Inches(4.4), Inches(2.5), Inches(1), Inches(0.3),
             "yes", size=11, bold=True, color=GREEN, font=FONT_BODY)
    add_line(s, Inches(7.4), Inches(2.4), Inches(8.9), Inches(3.0),
             MUTED, width_pt=2, arrow=True)
    add_text(s, Inches(8.0), Inches(2.5), Inches(1), Inches(0.3),
             "no", size=11, bold=True, color=RED, font=FONT_BODY)
    # yes branch
    add_rect(s, Inches(1.8), Inches(3.05), Inches(4.2), Inches(1.0),
             fill=WHITE, line=PRIMARY, line_width=2)
    add_text(s, Inches(1.85), Inches(3.1), Inches(4.1), Inches(0.45),
             "Use the managed platform on that cloud",
             size=13, bold=True, color=INK, align=PP_ALIGN.CENTER,
             font=FONT_HEAD)
    add_text(s, Inches(1.85), Inches(3.55), Inches(4.1), Inches(0.4),
             "SageMaker / Vertex / Azure ML",
             size=11, italic=True, color=MUTED,
             align=PP_ALIGN.CENTER, font=FONT_BODY)
    # no — second question
    add_rect(s, Inches(7.5), Inches(3.05), Inches(4.5), Inches(1.0),
             fill=AMBER, line=AMBER)
    add_text(s, Inches(7.55), Inches(3.1), Inches(4.4), Inches(0.85),
             "Are you already running Kubernetes?",
             size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER,
             valign=MSO_ANCHOR.MIDDLE, font=FONT_HEAD, no_margin=True)
    add_line(s, Inches(8.5), Inches(4.05), Inches(7.1), Inches(4.55),
             MUTED, width_pt=2, arrow=True)
    add_text(s, Inches(7.0), Inches(4.15), Inches(1), Inches(0.3),
             "yes", size=11, bold=True, color=GREEN, font=FONT_BODY)
    add_rect(s, Inches(5.0), Inches(4.55), Inches(4.0), Inches(1.0),
             fill=WHITE, line=PRIMARY, line_width=2)
    add_text(s, Inches(5.05), Inches(4.6), Inches(3.9), Inches(0.45),
             "Argo / Flyte / Kubeflow + MLflow",
             size=13, bold=True, color=INK, align=PP_ALIGN.CENTER,
             font=FONT_HEAD)
    add_text(s, Inches(5.05), Inches(5.05), Inches(3.9), Inches(0.45),
             "k8s-native orchestration; MLflow for the model side",
             size=10, italic=True, color=MUTED,
             align=PP_ALIGN.CENTER, font=FONT_BODY)
    add_line(s, Inches(11.0), Inches(4.05), Inches(11.0), Inches(4.55),
             MUTED, width_pt=2, arrow=True)
    add_text(s, Inches(11.1), Inches(4.15), Inches(1), Inches(0.3),
             "no", size=11, bold=True, color=RED, font=FONT_BODY)
    add_rect(s, Inches(9.2), Inches(4.55), Inches(3.7), Inches(1.0),
             fill=PRIMARY, line=PRIMARY)
    add_text(s, Inches(9.25), Inches(4.6), Inches(3.6), Inches(0.45),
             "MLflow + Airflow",
             size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER,
             font=FONT_HEAD)
    add_text(s, Inches(9.25), Inches(5.05), Inches(3.6), Inches(0.45),
             "the demo we just built — fits 80% of teams",
             size=10, italic=True, color=_rgb("BAE6FD"),
             align=PP_ALIGN.CENTER, font=FONT_BODY)
    add_text(s, Inches(0.7), Inches(6.5), Inches(12), Inches(0.4),
             "Re-evaluate every 18 months — defaults move.",
             size=13, italic=True, color=MUTED,
             align=PP_ALIGN.CENTER, font=FONT_BODY)
    add_footer(s, SEC7, page, total)


def slide_when_to_switch(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "When to switch (and to what)", "Triggers for re-evaluation")
    triggers = [
        ("Team size crosses 10 ML engineers",
         "MLflow UI starts feeling thin — consider W&B or Neptune for collab; consider Dagster for asset-oriented codebase."),
        ("You move to Kubernetes",
         "Airflow KubernetesExecutor works, but Argo / Flyte / Kubeflow are pod-native and feel less awkward."),
        ("Streaming / sub-second triggers",
         "Airflow's task latency stops being acceptable. Move to Temporal or stream processors (Flink, Faust)."),
        ("Lakehouse becomes the warehouse",
         "Databricks (managed MLflow) or Vertex (BigQuery-native) reduce duplicate plumbing."),
        ("Compliance audit failure",
         "Switch to a single platform with first-class lineage (Vertex / SageMaker), or formalize lineage with Dagster + OpenLineage."),
        ("DAG file count > 200",
         "Airflow scheduler parsing becomes a real cost. Consider DAG factories, or migrate to Dagster's asset model."),
    ]
    for i, (t, d) in enumerate(triggers):
        col, row = i % 2, i // 2
        add_card(s, Inches(0.6 + col * 6.3), Inches(1.7 + row * 1.65),
                 Inches(6.0), Inches(1.55),
                 title=t, body=d, color=AMBER, body_size=11)
    add_footer(s, SEC7, page, total)


def slide_scenarios(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Three concrete scenarios", "Pattern matching")
    scenarios = [
        ("Small startup (3 engineers, AWS)",
         "Start with MLflow + Airflow self-hosted on a single EC2.\nWhen traffic justifies it, move serving to SageMaker Endpoints.\nResist the urge to add Kubernetes for at least 12 months.",
         PRIMARY),
        ("Regulated enterprise (banking, on-prem)",
         "MLflow self-hosted with SSO; Postgres on the corporate cluster; S3 → MinIO on-prem.\nAirflow with KubernetesExecutor; everything has an audit log.\nTwo registries: dev and prod, each with its own tracking server.",
         AMBER),
        ("Kubernetes-native shop (50+ engineers)",
         "Argo Workflows or Flyte for orchestration (not Airflow).\nMLflow as the model registry only; KServe for serving.\nOr just adopt Kubeflow + MLflow (Kubeflow's pipelines + MLflow's tracking).",
         PRIMARY),
    ]
    for i, (t, d, color) in enumerate(scenarios):
        add_card(s, Inches(0.7 + i * 4.2), Inches(1.7),
                 Inches(4.0), Inches(5.0),
                 title=t, body=d, color=color, body_size=12)
    add_footer(s, SEC7, page, total)


def slide_anti_patterns(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Anti-patterns to avoid", "Stuff that bites people")
    items = [
        ("Logging only the trained model",
         "Without params + metrics + signature + commit, you can't reproduce or compare."),
        ("Manual promotion via UI",
         "Becomes the bottleneck and the single point of mistake. Always automate with a metric gate."),
        ("One MLflow server for dev + prod",
         "Aliases collide, audit trail muddles. Run one per environment."),
        ("Heavy data passed via XCom",
         "Pickle limits, scheduler load. Pass references; store data in S3 / warehouse."),
        ("Latest pip everywhere",
         "Break version-pin in requirements.txt and the next docker build crashes silently."),
        ("No data tests",
         "The model can't tell you the schema changed; only contract tests can."),
        ("Treating retraining as a quarterly project",
         "Either automate it now or accept that you'll forget by Q3."),
        ("Building everything custom",
         "If 80% of your code is plumbing, you bought the wrong tool."),
    ]
    for i, (t, d) in enumerate(items):
        col, row = i % 2, i // 2
        add_card(s, Inches(0.6 + col * 6.3), Inches(1.7 + row * 1.25),
                 Inches(6.0), Inches(1.15),
                 title=t, body=d, color=RED, body_size=11)
    add_footer(s, SEC7, page, total)


def slide_resources(prs, page, total):
    s = blank_slide(prs); set_bg(s, BG_LIGHT)
    add_title_bar(s, "Resources", "Read these next")
    items = [
        ("MLflow docs", "mlflow.org/docs — start with Tracking, Model Registry, deployment"),
        ("Airflow docs", "airflow.apache.org — TaskFlow, dynamic mapping, deferrable operators"),
        ("Continuous Delivery for ML (CD4ML)", "Sato, Wider, Windheuser (Martin Fowler, 2019)"),
        ("Hidden Technical Debt in ML Systems", "Sculley et al., NeurIPS 2015 — still painfully accurate"),
        ("Made With ML / Eugene Yan", "practical patterns for monitoring, evaluation, drift"),
        ("MLOps Community Slack / podcast", "current discourse, tool comparisons, war stories"),
        ("Databricks Big Book of MLOps", "free PDF, opinionated but well-argued"),
        ("Awesome MLOps (github)", "curated list — start here when scouting alternatives"),
    ]
    for i, (t, d) in enumerate(items):
        col, row = i % 2, i // 2
        add_card(s, Inches(0.6 + col * 6.3), Inches(1.7 + row * 1.25),
                 Inches(6.0), Inches(1.15),
                 title=t, body=d, color=PRIMARY, body_size=11)
    add_footer(s, SEC7, page, total)


def slide_thanks(prs):
    s = blank_slide(prs); set_bg(s, BG_DARK)
    add_rect(s, 0, 0, Inches(0.4), SH, fill=PRIMARY, line=PRIMARY)
    add_text(s, Inches(1), Inches(1.6), Inches(11), Inches(0.5),
             "THANKS", size=16, bold=True, color=AMBER, char_spacing=8,
             font=FONT_HEAD, no_margin=True)
    add_text(s, Inches(1), Inches(2.2), Inches(11), Inches(1.5),
             "Questions?", size=80, bold=True, color=WHITE,
             font=FONT_HEAD, no_margin=True)
    add_text(s, Inches(1), Inches(4.0), Inches(11), Inches(0.6),
             "MLflow + Airflow for MLOps  ·  continuous training and deployment",
             size=18, italic=True, color=SLATE_94, font=FONT_BODY,
             no_margin=True)
    cos = [
        ("Code", "demo-app/   on the workspace"),
        ("Run", "docker compose up -d"),
        ("Watch", "dashboard :8501"),
    ]
    for i, (t, d) in enumerate(cos):
        x = Inches(1 + i * 4)
        add_rect(s, x, Inches(5.3), Inches(3.6), Inches(1.4),
                 fill=BG_DARK_ALT, line=PRIMARY, line_width=1)
        add_text(s, x, Inches(5.4), Inches(3.6), Inches(0.5),
                 t, size=18, bold=True, color=AMBER,
                 align=PP_ALIGN.CENTER, font=FONT_HEAD)
        add_text(s, x, Inches(5.95), Inches(3.6), Inches(0.6),
                 d, size=13, color=SLATE_CB,
                 align=PP_ALIGN.CENTER, font=FONT_MONO)


# ============================================================================
# Main
# ============================================================================
def build(out: str = "MLflow-Airflow-MLOps.pptx") -> int:
    prs = Presentation()
    prs.slide_width = SW
    prs.slide_height = SH

    # Each entry is one slide (or a section divider).
    # Some functions take (prs, page, total); dividers take (prs, num, label, sub).
    plan = [
        ("title", lambda p, page, t: slide_title(p)),
        ("agenda", lambda p, page, t: slide_agenda(p, page, t)),
        ("div1", lambda p, page, t: section_divider(p, 1, "The MLOps Problem",
                                                    "What breaks between a notebook and a service that earns money")),
        ("notebook_to_prod", slide_notebook_to_prod),
        ("lifecycle", slide_lifecycle),
        ("what_is_mlops", slide_what_is_mlops),
        ("why_mlflow_airflow", slide_why_mlflow_airflow),
        ("ref_arch", slide_reference_architecture),
        ("mermaid", slide_mermaid),
        ("div2", lambda p, page, t: section_divider(p, 2, "MLflow Deep Dive",
                                                    "Tracking, Models, Registry — the experiment-to-artifact backbone")),
        ("mlflow_components", slide_mlflow_components),
        ("tracking_concepts", slide_tracking_concepts),
        ("tracking_code", slide_tracking_code),
        ("models_flavors", slide_models_flavors),
        ("signatures", slide_signatures),
        ("autologging", slide_autologging),
        ("registry_concepts", slide_registry_concepts),
        ("registry_code", slide_registry_code),
        ("mlflow_arch", slide_mlflow_arch),
        ("mlflow_projects", slide_mlflow_projects),
        ("mlflow_gotchas", slide_mlflow_gotchas),
        ("div3", lambda p, page, t: section_divider(p, 3, "Airflow Deep Dive",
                                                    "DAGs, operators, executors — the workhorse for ML pipelines")),
        ("airflow_concepts", slide_airflow_concepts),
        ("airflow_arch", slide_airflow_arch),
        ("why_airflow", slide_why_airflow),
        ("dag_excerpt", slide_dag_excerpt),
        ("integration_patterns", slide_integration_patterns),
        ("div4", lambda p, page, t: section_divider(p, 4, "CI/CD for ML",
                                                    "Continuous integration, training, delivery — and what triggers what")),
        ("cicd_vocab", slide_cicd_vocab),
        ("ci_layers", slide_ci_layers),
        ("ct_triggers", slide_ct_triggers),
        ("deploy_patterns", slide_deploy_patterns),
        ("promotion", slide_promotion),
        ("div5", lambda p, page, t: section_divider(p, 5, "Demo + Dashboard",
                                                    "End-to-end sklearn pipeline + Streamlit operator panel")),
        ("demo_overview", slide_demo_overview),
        ("project_layout", slide_project_layout),
        ("train_highlights", slide_train_highlights),
        ("dag_steps", slide_dag_steps),
        ("serve_code", slide_serve_code),
        ("pred_log", slide_pred_log),
        ("dashboard_overview", slide_dashboard_overview),
        ("dashboard_mockup", slide_dashboard_mockup),
        ("dashboard_retrain", slide_dashboard_retrain),
        ("framework_overview", slide_framework_overview),
        ("framework_repro", slide_framework_repro),
        ("framework_serving", slide_framework_serving),
        ("framework_choice", slide_framework_choice),
        ("div6", lambda p, page, t: section_divider(p, 6, "Dockerization",
                                                    "When to containerize, and what the compose stack looks like")),
        ("when_dockerize", slide_when_to_dockerize),
        ("compose_stack", slide_compose_stack),
        ("compose_to_k8s", slide_compose_to_k8s),
        ("div7", lambda p, page, t: section_divider(p, 7, "Alternatives & Selection",
                                                    "Where MLflow + Airflow stop being the right answer")),
        ("tracking_alts", slide_tracking_alts),
        ("orchestrator_alts", slide_orchestrator_alts),
        ("e2e_platforms", slide_e2e_platforms),
        ("criteria", slide_criteria),
        ("decision_tree", slide_decision_tree),
        ("when_switch", slide_when_to_switch),
        ("scenarios", slide_scenarios),
        ("anti_patterns", slide_anti_patterns),
        ("resources", slide_resources),
        ("thanks", lambda p, page, t: slide_thanks(p)),
    ]
    total = len(plan)
    for i, (_, fn) in enumerate(plan, start=1):
        fn(prs, i, total)

    prs.save(out)
    print(f"built {total} slides → {out}")
    return total


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("-o", "--out",
                    default="MLflow-Airflow-MLOps.pptx",
                    help="output path")
    args = ap.parse_args(argv)
    build(args.out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
