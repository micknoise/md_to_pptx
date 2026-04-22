#!/usr/bin/env python3
"""
md_to_pptx.py — Convert lecture slides from the CCI draft-markdown format to PowerPoint.

Usage
-----
    python md_to_pptx.py input.md [output.pptx]

If the output path is omitted the .pptx is written alongside the input file
with the same stem (e.g. week2_lecture_slides.pptx).


═══════════════════════════════════════════════════════════════════
MARKDOWN FORMAT SPECIFICATION (read this before authoring slides)
═══════════════════════════════════════════════════════════════════

The file is a single UTF-8 Markdown document.  Sections are separated
by a slide-break line.  Each section maps to exactly one PowerPoint slide.

──────────────────────────────────────────────────────────────────
1.  SLIDE SEPARATOR
──────────────────────────────────────────────────────────────────
A line containing only  ---  with a blank line both before AND after it:

    (blank line)
    ---
    (blank line)

This is the standard Markdown horizontal rule.  Every  ---  in the
document is treated as a slide boundary — do NOT use  ---  inside
slide body text for any other purpose.

──────────────────────────────────────────────────────────────────
2.  PREAMBLE / TITLE SLIDE  (the block before the first  ---)
──────────────────────────────────────────────────────────────────
The very first section (before the first slide separator) becomes
slide 1 — typically a title slide.  The converter extracts the
title from the first  #  or  ##  heading it finds in that block;
all remaining non-heading lines become the body.

Example preamble:

    # My Course Title
    ## Practice as Research — Lecture 2
    ### How practice produces knowledge

    Presenter Name — Institution

    *Optional italicised sub-note.*

──────────────────────────────────────────────────────────────────
3.  REGULAR SLIDE HEADING  (required on every non-preamble slide)
──────────────────────────────────────────────────────────────────
Each slide section must begin with a heading in this exact form:

    ## Slide N — Slide title text

Rules:
  • Must be the first non-blank line of the section.
  • "Slide" is case-insensitive.
  • N is any integer (used for display only; slides are ordered by
    document position, not by this number).
  • The separator between N and the title may be an em dash  —
    an en dash  –  or a plain hyphen  -.
  • The title text may contain inline markdown (**bold**, *italic*,
    [link](url)).
  • Do not use  ##  for anything else inside a slide section;
    use  ###  for sub-headings within the body (see §6 below).

Valid examples:
    ## Slide 1 — Introduction
    ## Slide 12 – Key Findings
    ## slide 3 - Methods

──────────────────────────────────────────────────────────────────
4.  BODY CONTENT
──────────────────────────────────────────────────────────────────
Everything between the slide heading and the speaker-note blockquote
(or the next  ---  if there is no speaker note) is the slide body.

Supported body elements:

  BULLET LIST
    Lines starting with  -   or  *   followed by a space.
    Produces a bulleted paragraph with a hanging indent.
    Example:
        - First point
        - Second point with **bold** word

  NUMBERED LIST
    Lines starting with a digit and a full stop:  1.  2.  3.  etc.
    The number is preserved in the output.  Indent is applied.
    Example:
        1. Step one
        2. Step two

  SUB-HEADING
    Lines starting with  ###  render as bold body text one size larger
    than the base font in the title colour.  Lines starting with  ##
    render two sizes larger (use sparingly — the slide heading already
    uses  ## ).
    Example:
        ### A sub-section title

  TABLE
    GFM-style pipe tables.  The separator row (|---|---|) is stripped
    automatically.  The first data row becomes a dark-background header
    row with white text.  Subsequent rows alternate white / light blue.
    All columns are equal width.
    Example:
        | Column A | Column B | Column C |
        |---|---|---|
        | alpha | beta | gamma |
        | **bold** | *italic* | plain |

  PLAIN PARAGRAPH
    Any other line is rendered as a plain paragraph.

  BLANK LINE
    A blank line between body elements inserts a small (4 pt) vertical
    spacer.  Use blank lines to group content visually.  Do not add
    excessive blank lines — each one consumes vertical space.

──────────────────────────────────────────────────────────────────
5.  INLINE MARKDOWN (supported everywhere in body and title)
──────────────────────────────────────────────────────────────────
  **bold text**       → bold run
  *italic text*       → italic run
  [display](url)      → display text only; the URL is discarded

  Nesting (e.g. ***bold-italic***) is NOT supported — use one or
  the other.  Raw HTML is NOT supported and will appear as literal text.

──────────────────────────────────────────────────────────────────
6.  SPEAKER NOTES
──────────────────────────────────────────────────────────────────
A blockquote at the end of a slide section whose first word-pair is
**Speaker note:** is captured as the presenter note for that slide.
It does NOT appear on the slide itself — only in the notes pane.

Format:
    > **Speaker note:** The note text goes here.

Multi-line notes: additional  >  lines are appended (joined with a
space) into one note paragraph:
    > **Speaker note:** First sentence.
    > Second sentence that continues the note.

Only ONE speaker note block per slide is supported.  It must come
after all body content.  Anything after the speaker note blockquote
(before the next  --- ) is ignored.

──────────────────────────────────────────────────────────────────
7.  FONT SIZE AUTO-SCALING
──────────────────────────────────────────────────────────────────
The body font size is chosen automatically based on the number of
non-blank lines in the slide body:

    ≤  6 lines  →  20 pt
    ≤ 10 lines  →  18 pt
    ≤ 14 lines  →  16 pt
    >  14 lines →  14 pt

Keep slides concise.  More than ~14 lines will look cramped.

──────────────────────────────────────────────────────────────────
8.  COMPLETE SINGLE-SLIDE EXAMPLE
──────────────────────────────────────────────────────────────────

    ## Slide 5 — Three core ideas

    A brief introductory sentence if needed.

    - **First idea** — short description
    - *Second idea* — short description
    - Third idea — short description

    ### Supporting sub-section

    1. Step A
    2. Step B

    | Concept | Source | Key claim |
    |---|---|---|
    | Iterative cycle | Smith & Dean | Practice and research interleave |
    | Evidence types  | Candy        | Artefact, docs, commentary |

    > **Speaker note:** Explain the three ideas briefly. Ask students
    > which one resonates most with their current project.

──────────────────────────────────────────────────────────────────
9.  WHAT IS NOT SUPPORTED
──────────────────────────────────────────────────────────────────
  • Images / figures  (no  ![]()  support)
  • Nested bullet lists  (sub-bullets are rendered flat)
  • Code fences  (``` blocks appear as plain text)
  • Blockquotes used for anything other than speaker notes
  • More than one table per slide  (only the first is placed correctly;
    a second table on the same slide will overlap)
  • Raw HTML tags
  • Footnotes, task lists, or other extended Markdown

──────────────────────────────────────────────────────────────────
10. FULL FILE SKELETON
──────────────────────────────────────────────────────────────────

    # Course Name
    ## Lecture N — Lecture subtitle

    Presenter Name — Institution

    *Optional italicised descriptor.*

    ---

    ## Slide 1 — First slide title

    Body content here.

    > **Speaker note:** Notes here.

    ---

    ## Slide 2 — Second slide title

    More body content.

    ---

    # End of deck

Note: a final section with no  ## Slide N  heading and no body
content (e.g. just  # End of deck ) is silently dropped.
"""

import re
import sys
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from lxml import etree

# ── Design tokens ───────────────────────────────────────────────────────────────
# All visual constants are collected here so they are easy to adjust without
# touching the rendering logic.  Sizes use python-pptx's EMU-based helpers
# (Inches, Pt).  Colours are 24-bit RGBColor tuples.

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

C_BG         = RGBColor(0xFF, 0xFF, 0xFF)   # white
C_RULE       = RGBColor(0x2E, 0x86, 0xAB)   # teal accent line under title
C_TITLE      = RGBColor(0x1A, 0x1A, 0x2E)   # near-black navy
C_BODY       = RGBColor(0x22, 0x22, 0x22)   # dark grey
C_NOTE_BG    = RGBColor(0xF5, 0xF5, 0xF5)
C_TABLE_HDR  = RGBColor(0x1A, 0x1A, 0x2E)
C_TABLE_HDR_TXT = RGBColor(0xFF, 0xFF, 0xFF)
C_TABLE_EVEN = RGBColor(0xEF, 0xF6, 0xFB)
C_TABLE_ODD  = RGBColor(0xFF, 0xFF, 0xFF)

FONT_TITLE   = "Helvetica Neue"
FONT_BODY    = "Helvetica Neue"

TITLE_H      = Inches(1.3)
CONTENT_TOP  = Inches(1.55)
MARGIN_L     = Inches(0.7)
MARGIN_R     = Inches(0.7)
CONTENT_W    = SLIDE_W - MARGIN_L - MARGIN_R
CONTENT_H    = SLIDE_H - CONTENT_TOP - Inches(0.3)


# ── Inline-markdown parser ────────────────────────────────────────────────────

_INLINE_RE = re.compile(
    r'\*\*([^*]+)\*\*'                  # **bold**
    r'|\*([^*]+)\*'                     # *italic*
    r'|\[([^\]]+)\]\(([^\)]+)\)'       # [display text](url)
)

def parse_inline(text: str) -> list[tuple[str, bool, bool, str | None]]:
    """
    Parse inline markdown and return a list of
    (text, bold, italic, url) tuples.

    - ``bold`` and ``italic`` are True when the span was wrapped in
      ``**`` or ``*`` respectively.
    - ``url`` is the raw URL string for ``[text](url)`` spans, or
      ``None`` for all other run types.  Callers should set
      ``run.hyperlink.address = url`` when url is not None.
    - Nesting (e.g. ``[**text**](url)``) is not supported; inner
      markers appear as literal characters inside the matched span.
    """
    runs = []
    pos = 0
    for m in _INLINE_RE.finditer(text):
        # plain text before this match
        if m.start() > pos:
            runs.append((text[pos:m.start()], False, False, None))
        if m.group(1) is not None:          # **bold**
            runs.append((m.group(1), True, False, None))
        elif m.group(2) is not None:        # *italic*
            runs.append((m.group(2), False, True, None))
        elif m.group(3) is not None:        # [display](url)
            runs.append((m.group(3), False, False, m.group(4)))
        pos = m.end()
    if pos < len(text):
        runs.append((text[pos:], False, False, None))
    return runs or [(text, False, False, None)]


def strip_inline(text: str) -> str:
    """Return plain text with all markdown formatting removed."""
    return "".join(t for t, _, _, _ in parse_inline(text))


# ── Text-frame helpers ────────────────────────────────────────────────────────

def _set_run_font(run, size_pt: float, bold: bool, italic: bool, colour: RGBColor):
    """Apply font properties to a single python-pptx text run."""
    run.font.name  = FONT_BODY
    run.font.size  = Pt(size_pt)
    run.font.bold  = bold
    run.font.italic = italic
    run.font.color.rgb = colour


def add_paragraph_with_inline(tf, text: str, size_pt: float,
                               colour: RGBColor, bold_override: bool = False,
                               indent_level: int = 0, bullet: bool = False,
                               alignment=PP_ALIGN.LEFT):
    """
    Append a paragraph to text-frame *tf* with inline markdown rendered as
    styled runs.  Returns the paragraph.
    """
    para = tf.add_paragraph()
    para.alignment = alignment
    pPr = para._pPr
    if pPr is None:
        pPr = para._p.get_or_add_pPr()

    if bullet:
        # set indent / hanging indent via XML
        pPr.set("indent",  "-342900")   # ~-0.38 cm  (hanging)
        pPr.set("marL",    str(int(342900 + indent_level * 342900)))
        # enable auto-numbering OFF but enable bullet
        buNone = pPr.find(qn("a:buNone"))
        if buNone is not None:
            pPr.remove(buNone)
        buChar = etree.SubElement(pPr, qn("a:buChar"))
        buChar.set("char", "•")
        buFont = etree.SubElement(pPr, qn("a:buFont"))
        buFont.set("typeface", FONT_BODY)
    else:
        # suppress any inherited bullets
        buNone = pPr.find(qn("a:buNone"))
        if buNone is None:
            etree.SubElement(pPr, qn("a:buNone"))
        if indent_level:
            pPr.set("marL", str(int(indent_level * 342900)))

    runs = parse_inline(text)
    for (t, b, i, url) in runs:
        run = para.add_run()
        run.text = t
        _set_run_font(run, size_pt, b or bold_override, i, colour)
        if url:
            run.hyperlink.address = url

    return para


# ── Shape-level helpers ───────────────────────────────────────────────────────

def add_textbox(slide, left, top, width, height):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    # python-pptx inserts one empty <a:p> by default; remove it so the
    # first add_paragraph() call occupies index 0.
    txBody = tf._txBody
    for p in txBody.findall(qn("a:p")):
        txBody.remove(p)
    return tf


def set_slide_bg(slide, colour: RGBColor):
    """Fill the slide background with a solid colour."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = colour


def add_rule(slide, top, colour: RGBColor = C_RULE,
             thickness_pt: float = 2.5):
    """Draw a thin horizontal line (as a 1-pt-high rectangle) under the title."""
    rule = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        MARGIN_L, top,
        CONTENT_W, Pt(thickness_pt)
    )
    rule.fill.solid()
    rule.fill.fore_color.rgb = colour
    rule.line.fill.background()   # no border on the rectangle


# ── Slide content builder ─────────────────────────────────────────────────────

def classify_lines(lines: list[str]):
    """
    Split a list of body lines into a list of block dicts:
      { type: 'paragraph'|'bullet'|'numbered'|'table'|'blank', ... }
    """
    blocks = []
    i = 0
    while i < len(lines):
        line = lines[i]
        # table: collect all consecutive | lines (including separator row)
        if line.startswith("|"):
            table_lines = []
            while i < len(lines) and lines[i].startswith("|"):
                if not re.match(r'^\|[-| :]+\|$', lines[i]):  # skip separator
                    table_lines.append(lines[i])
                i += 1
            blocks.append({"type": "table", "rows": table_lines})
            continue
        # bullet
        if re.match(r'^[-*]\s+', line):
            blocks.append({"type": "bullet",
                           "text": re.sub(r'^[-*]\s+', '', line)})
            i += 1
            continue
        # numbered list
        if re.match(r'^\d+\.\s+', line):
            num = re.match(r'^(\d+)\.\s+(.*)', line)
            blocks.append({"type": "numbered",
                           "num": num.group(1),
                           "text": num.group(2)})
            i += 1
            continue
        # blank
        if line.strip() == "":
            blocks.append({"type": "blank"})
            i += 1
            continue
        # normal paragraph (could be a ### sub-heading or plain text)
        blocks.append({"type": "paragraph", "text": line})
        i += 1

    return blocks


def render_blocks(tf, blocks, base_size: float = 18):
    """
    Render a list of classified blocks (from classify_lines) into *tf*.

    base_size controls the body font size in points; the caller chooses
    this based on how many lines the slide contains (see build_pptx).
    Tables are skipped here — they are handled as separate shape objects
    by the caller before this function is invoked.
    """
    last_type = None
    for block in blocks:
        btype = block["type"]

        if btype == "blank":
            # small spacer paragraph
            if last_type not in (None, "blank"):
                p = tf.add_paragraph()
                p._pPr  # ensure pPr exists
                pPr = p._p.get_or_add_pPr()
                etree.SubElement(pPr, qn("a:buNone"))
                p.add_run().font.size = Pt(4)
            last_type = btype
            continue

        if btype == "paragraph":
            text = block["text"]
            # sub-heading (### or ##)
            if text.startswith("### "):
                add_paragraph_with_inline(tf, text[4:], base_size + 1,
                                         C_TITLE, bold_override=True)
            elif text.startswith("## "):
                add_paragraph_with_inline(tf, text[3:], base_size + 2,
                                         C_TITLE, bold_override=True)
            else:
                add_paragraph_with_inline(tf, text, base_size, C_BODY)

        elif btype == "bullet":
            add_paragraph_with_inline(tf, block["text"], base_size, C_BODY,
                                      bullet=True)

        elif btype == "numbered":
            # render as  "1.  text"  with a hanging indent
            full = f"{block['num']}.  {block['text']}"
            add_paragraph_with_inline(tf, full, base_size, C_BODY,
                                      indent_level=1)

        elif btype == "table":
            # tables are rendered separately — skip here
            pass

        last_type = btype


def add_table_to_slide(slide, rows: list[str],
                        top: float, left: float, width: float):
    """
    Parse markdown table rows and add a python-pptx table shape.
    Returns the bottom edge (top + height).
    """
    # parse cells
    parsed = []
    for row in rows:
        cells = [c.strip() for c in row.strip().strip("|").split("|")]
        parsed.append(cells)

    if not parsed:
        return top

    ncols = max(len(r) for r in parsed)
    nrows = len(parsed)

    row_h   = Inches(0.42)
    height  = row_h * nrows

    tbl = slide.shapes.add_table(nrows, ncols, left, int(top), int(width), int(height)).table

    col_w = width / ncols
    for ci in range(ncols):
        tbl.columns[ci].width = int(col_w)

    for ri, row in enumerate(parsed):
        for ci in range(ncols):
            cell_text = row[ci] if ci < len(row) else ""
            cell = tbl.cell(ri, ci)

            # background
            fill = cell.fill
            fill.solid()
            if ri == 0:
                fill.fore_color.rgb = C_TABLE_HDR
            elif ri % 2 == 0:
                fill.fore_color.rgb = C_TABLE_EVEN
            else:
                fill.fore_color.rgb = C_TABLE_ODD

            # text
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            runs_data = parse_inline(cell_text)
            for (t, b, i, url) in runs_data:
                run = p.add_run()
                run.text = t
                run.font.name   = FONT_BODY
                run.font.size   = Pt(13)
                run.font.bold   = (ri == 0) or b
                run.font.italic = i
                run.font.color.rgb = C_TABLE_HDR_TXT if ri == 0 else C_BODY
                if url:
                    run.hyperlink.address = url

    return top + height


# ── Slide-note helper ─────────────────────────────────────────────────────────

def set_notes(slide, note_text: str):
    """Write plain text into the slide's notes placeholder."""
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    tf.clear()
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = note_text
    run.font.size = Pt(11)
    run.font.name = FONT_BODY


# ── Markdown parser ───────────────────────────────────────────────────────────

_SLIDE_HEADING = re.compile(r'^##\s+Slide\s+\d+\s*[—–-]+\s*(.*)', re.IGNORECASE)
_SPEAKER_NOTE  = re.compile(r'^>\s*\*\*Speaker note:\*\*\s*(.*)', re.IGNORECASE)


def parse_slides(md_text: str) -> list[dict]:
    """
    Parse the full markdown text and return a list of slide dicts.

    Each dict has the shape:
        {
            'title': str,       # slide heading text (plain or inline-md)
            'body':  [str],     # raw body lines, including blank lines
            'note':  str,       # speaker note as a single plain-text string
        }

    Splitting logic
    ---------------
    The document is split on  \n---\n  (horizontal rule with surrounding
    newlines).  Each resulting section is examined for a slide heading
    matching the regex:  ## Slide <N> [—–-] <title>

    The first section that does NOT contain such a heading is treated as
    the preamble / title slide.  Its title is extracted from the first
    # or ## heading found; all other lines become the body.

    Sections that contain neither a slide heading nor any body text
    (e.g. a trailing  # End of deck  marker) are silently dropped.

    Speaker notes
    -------------
    A blockquote line matching  > **Speaker note:** ...  triggers note
    capture.  Subsequent lines starting with  >  are appended (joined
    with a space).  The note and all  >  lines are excluded from the
    body list.
    """
    raw_sections = re.split(r'\n---\n', md_text)

    slides = []

    for section in raw_sections:
        lines = section.strip().splitlines()
        if not lines:
            continue

        title = ""
        body  = []
        note  = ""
        note_lines = []
        in_note = False

        for line in lines:
            # slide heading
            m = _SLIDE_HEADING.match(line)
            if m:
                title = m.group(1).strip()
                in_note = False
                continue

            # speaker note (blockquote)
            mn = _SPEAKER_NOTE.match(line)
            if mn:
                note_lines = [mn.group(1).strip()]
                in_note = True
                continue

            # continuation of speaker note (further > lines)
            if in_note and line.startswith(">"):
                note_lines.append(line.lstrip("> ").strip())
                continue

            # everything else is body
            in_note = False
            body.append(line)

        note = " ".join(note_lines)

        # strip trailing blank lines from body
        while body and body[-1].strip() == "":
            body.pop()

        if not title and not body:
            continue

        # the preamble (no ## Slide heading) → title slide
        if not title:
            # pick the most prominent non-empty line
            for l in lines:
                if l.startswith("# "):
                    title = l[2:].strip()
                    break
                if l.startswith("## "):
                    title = l[3:].strip()
                    break
            if not title and lines:
                title = strip_inline(lines[0])

        slides.append({"title": title, "body": body, "note": note})

    return slides


# ── PowerPoint builder ────────────────────────────────────────────────────────

def build_pptx(slides: list[dict]) -> Presentation:
    """
    Convert a list of slide dicts (as returned by parse_slides) into a
    python-pptx Presentation object.

    Layout per slide
    ----------------
    All slides use the blank layout (index 6) so no placeholder text
    from the theme leaks through.  Every element is placed manually:

      • Title textbox   — top 0.35 in, full content width, 1.3 in tall.
                          Bold, 24 pt (28 pt for slide 1).
      • Colour rule     — thin teal rectangle immediately below the title.
      • Body textbox    — starts at CONTENT_TOP (1.55 in), fills the
                          remaining height.  Font size is auto-scaled
                          (see §7 of the module docstring).
      • Table shape(s)  — inserted inline if the body contains pipe-table
                          rows; placed using a running y-cursor so that
                          text above and below the table is not overlapped.
      • Slide number    — bottom-right corner, 10 pt grey.
      • Speaker notes   — written to the notes pane (not visible on slide).
    """
    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H

    blank_layout = prs.slide_layouts[6]   # completely blank

    for idx, slide_data in enumerate(slides):
        slide = prs.slides.add_slide(blank_layout)
        set_slide_bg(slide, C_BG)

        title_text = slide_data["title"]
        body_lines = slide_data["body"]
        note_text  = slide_data["note"]

        # ── Title box ──────────────────────────────────────────────────────
        title_tf = add_textbox(slide,
                               left=MARGIN_L, top=Inches(0.35),
                               width=CONTENT_W, height=TITLE_H)

        title_para = title_tf.add_paragraph()
        title_para.alignment = PP_ALIGN.LEFT
        pPr = title_para._p.get_or_add_pPr()
        etree.SubElement(pPr, qn("a:buNone"))

        runs_data = parse_inline(title_text)
        for (t, b, i, url) in runs_data:
            r = title_para.add_run()
            r.text = t
            r.font.name   = FONT_TITLE
            r.font.size   = Pt(28) if idx == 0 else Pt(24)
            r.font.bold   = True
            r.font.italic = i
            r.font.color.rgb = C_TITLE
            if url:
                r.hyperlink.address = url

        # thin rule beneath title
        rule_top = Inches(0.35) + TITLE_H - Inches(0.1)
        add_rule(slide, top=rule_top)

        # ── Body ────────────────────────────────────────────────────────────
        # Separate table rows from the rest
        # We need to walk body_lines and identify table regions

        # Decide font size based on body length
        n_lines = len([l for l in body_lines if l.strip()])
        if n_lines <= 6:
            body_size = 20
        elif n_lines <= 10:
            body_size = 18
        elif n_lines <= 14:
            body_size = 16
        else:
            body_size = 14

        # Split body into segments: plain-text segments and table segments
        segments = []       # list of ('text', [lines]) or ('table', [lines])
        current_text = []

        for line in body_lines:
            if line.startswith("|"):
                if current_text:
                    segments.append(("text", current_text))
                    current_text = []
                # accumulate table rows
                if segments and segments[-1][0] == "table":
                    segments[-1][1].append(line)
                else:
                    segments.append(("table", [line]))
            else:
                current_text.append(line)

        if current_text:
            segments.append(("text", current_text))

        # Now render segments sequentially, tracking the y-cursor
        y_cursor = CONTENT_TOP

        for seg_type, seg_lines in segments:
            if seg_type == "table":
                # filter separator rows
                table_rows = [l for l in seg_lines
                              if not re.match(r'^\|[-| :]+\|$', l)]
                if table_rows:
                    n_tbl_rows = len(table_rows)
                    tbl_height = Inches(0.42) * n_tbl_rows
                    bottom = add_table_to_slide(
                        slide, table_rows,
                        top=y_cursor,
                        left=MARGIN_L,
                        width=CONTENT_W
                    )
                    y_cursor = bottom + Inches(0.15)

            else:  # text segment
                if not any(l.strip() for l in seg_lines):
                    continue

                remaining_h = SLIDE_H - y_cursor - Inches(0.25)
                tf = add_textbox(slide,
                                 left=MARGIN_L, top=y_cursor,
                                 width=CONTENT_W, height=remaining_h)

                blocks = classify_lines(seg_lines)
                render_blocks(tf, blocks, base_size=body_size)

                # approximate text height to advance cursor
                # (pptx doesn't give us real text height easily)
                text_line_count = sum(
                    1 for b in blocks if b["type"] != "blank"
                )
                approx_h = Pt(body_size + 8) * text_line_count
                y_cursor += approx_h + Inches(0.1)

        # ── Slide number (bottom right) ────────────────────────────────────
        num_tf = add_textbox(slide,
                             left=SLIDE_W - Inches(1.2),
                             top=SLIDE_H - Inches(0.45),
                             width=Inches(1.0), height=Inches(0.35))
        p = num_tf.add_paragraph()
        p.alignment = PP_ALIGN.RIGHT
        pPr = p._p.get_or_add_pPr()
        etree.SubElement(pPr, qn("a:buNone"))
        r = p.add_run()
        r.text = str(idx + 1)
        r.font.name  = FONT_BODY
        r.font.size  = Pt(10)
        r.font.color.rgb = RGBColor(0xAA, 0xAA, 0xAA)

        # ── Speaker notes ──────────────────────────────────────────────────
        if note_text:
            set_notes(slide, note_text)

    return prs


# ── Entry point ───────────────────────────────────────────────────────────────

def main():
    """
    CLI entry point.  Reads the markdown file, parses it, builds the
    Presentation, and saves it.  Prints a summary line for each step.
    """
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    input_path  = Path(sys.argv[1])
    output_path = Path(sys.argv[2]) if len(sys.argv) >= 3 else input_path.with_suffix(".pptx")

    if not input_path.exists():
        print(f"Error: file not found: {input_path}")
        sys.exit(1)

    md_text = input_path.read_text(encoding="utf-8")
    slides  = parse_slides(md_text)

    print(f"Parsed {len(slides)} slides.")

    prs = build_pptx(slides)
    prs.save(output_path)

    print(f"Saved → {output_path}")


if __name__ == "__main__":
    main()
