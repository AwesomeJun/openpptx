"""Core helper functions for python-pptx with robust fallbacks.

These helpers were born from real-world PPTX editing — handling broken
note placeholders, XML-level slide reordering, and cross-template
compatibility issues that python-pptx alone doesn't solve.
"""

from __future__ import annotations

import copy
from typing import Optional

from lxml import etree
from pptx import Presentation as _Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

# ── Namespace map for XML operations ──────────────────────────────────
NSMAP = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

# Default page-number position (bottom-right for 16:9 widescreen)
_PN_LEFT = Emu(8503920)
_PN_TOP = Emu(4846320)
_PN_W = Emu(548640)
_PN_H = Emu(228600)


# ═══════════════════════════════════════════════════════════════════════
#  Speaker Notes — 3-layer fallback
# ═══════════════════════════════════════════════════════════════════════

def set_notes(slide, text: str) -> bool:
    """Set speaker notes with a 3-layer fallback for problematic templates.

    Some PPTX files (especially those edited in PowerPoint and re-saved)
    lose the notes placeholder reference, causing ``notes_text_frame`` to
    return ``None``.  This function handles three progressively deeper
    strategies:

    1. ``notes_text_frame`` — the normal python-pptx API.
    2. ``placeholders[idx=1]`` — direct placeholder access.
    3. XML ``<p:sp>`` injection — builds the notes body element from scratch.

    Returns True if notes were set successfully.
    """
    ns = slide.notes_slide  # creates notes slide if absent

    # Layer 1: notes_text_frame
    tf = ns.notes_text_frame
    if tf is not None:
        _clear_text_frame(tf)
        tf.paragraphs[0].text = text
        return True

    # Layer 2: placeholder idx=1
    for ph in ns.placeholders:
        if ph.placeholder_format.idx == 1:
            ph.text = text
            return True

    # Layer 3: XML injection
    sp_tree = ns._element.find(".//p:cSld/p:spTree", NSMAP)
    if sp_tree is None:
        return False

    lines = text.split("\n")
    para_xml = ""
    for line in lines:
        escaped = (
            line.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        )
        para_xml += (
            f'<a:p xmlns:a="{NSMAP["a"]}">'
            f'<a:r><a:rPr lang="en-US" dirty="0"/>'
            f"<a:t>{escaped}</a:t></a:r></a:p>"
        )

    sp_xml = (
        f'<p:sp xmlns:p="{NSMAP["p"]}" xmlns:a="{NSMAP["a"]}"'
        f' xmlns:r="{NSMAP["r"]}">'
        "<p:nvSpPr>"
        '<p:cNvPr id="99" name="Notes Placeholder"/>'
        "<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr>"
        '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr>'
        "</p:nvSpPr><p:spPr/><p:txBody>"
        "<a:bodyPr/><a:lstStyle/>"
        f"{para_xml}"
        "</p:txBody></p:sp>"
    )
    sp_tree.append(etree.fromstring(sp_xml))
    return True


def get_notes(slide) -> str:
    """Extract speaker notes text from a slide."""
    if not slide.has_notes_slide:
        return ""
    tf = slide.notes_slide.notes_text_frame
    if tf is not None:
        return tf.text.strip()
    # Fallback: read from XML
    ns_elem = slide.notes_slide._element
    texts = ns_elem.findall(f".//{{{NSMAP['a']}}}t")
    return " ".join((t.text or "") for t in texts).strip()


# ═══════════════════════════════════════════════════════════════════════
#  Text Replacement
# ═══════════════════════════════════════════════════════════════════════

def replace_slide_text(slide, old: str, new: str) -> int:
    """Replace *old* with *new* in all text shapes on *slide*.

    Returns the number of replacements made.
    """
    count = 0
    for shape in slide.shapes:
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if old in run.text:
                        run.text = run.text.replace(old, new)
                        count += 1
    return count


def replace_in_notes(slide, old: str, new: str) -> int:
    """Replace *old* with *new* in speaker notes.

    Returns the number of replacements made.
    """
    count = 0
    if not slide.has_notes_slide:
        return 0
    tf = slide.notes_slide.notes_text_frame
    if tf is None:
        return 0
    for para in tf.paragraphs:
        for run in para.runs:
            if old in run.text:
                run.text = run.text.replace(old, new)
                count += 1
    return count


# ═══════════════════════════════════════════════════════════════════════
#  Page Numbers
# ═══════════════════════════════════════════════════════════════════════

def add_page_number(
    slide,
    num_str: str,
    left: int = _PN_LEFT,
    top: int = _PN_TOP,
    width: int = _PN_W,
    height: int = _PN_H,
    font_size: int = 10,
    color: tuple[int, int, int] = (0x89, 0x89, 0x89),
) -> None:
    """Add a page-number text box to *slide* at the given position."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.text = num_str
    p.font.size = Pt(font_size)
    p.font.color.rgb = RGBColor(*color)
    p.alignment = PP_ALIGN.RIGHT


def update_page_number(
    slide,
    new_num: int | str,
    expected_left: int = _PN_LEFT,
    expected_top: int = _PN_TOP,
) -> bool:
    """Update an existing page-number text box.  Returns True if found."""
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        if shape.left != expected_left or shape.top != expected_top:
            continue
        for para in shape.text_frame.paragraphs:
            t = para.text.strip()
            if t.isdigit() and len(t) <= 3:
                for run in para.runs:
                    run.text = str(new_num)
                return True
    return False


def renumber_all_slides(
    prs,
    start: int = 1,
    skip_first: bool = True,
) -> int:
    """Renumber all slides sequentially.

    Args:
        prs: Presentation object.
        start: First page number (applied to slide 2 if *skip_first*).
        skip_first: If True, slide 1 (title) gets no number.

    Returns:
        Number of slides numbered.
    """
    count = 0
    begin = 1 if skip_first else 0
    for idx in range(begin, len(prs.slides)):
        slide = prs.slides[idx]
        num = start + (idx - begin)
        if not update_page_number(slide, num):
            add_page_number(slide, str(num))
        count += 1
    return count


# ═══════════════════════════════════════════════════════════════════════
#  Slide Manipulation
# ═══════════════════════════════════════════════════════════════════════

def move_slide(prs, from_index: int, to_index: int) -> None:
    """Move a slide from *from_index* to *to_index* (0-based).

    Uses XML manipulation on ``<p:sldIdLst>`` because python-pptx has no
    built-in slide reorder API.
    """
    pres_elm = prs.part._element
    sldIdLst = pres_elm.find("p:sldIdLst", NSMAP)
    if sldIdLst is None:
        raise ValueError("Cannot find sldIdLst in presentation XML")

    entries = list(sldIdLst)
    if from_index < 0 or from_index >= len(entries):
        raise IndexError(f"from_index {from_index} out of range")
    if to_index < 0 or to_index >= len(entries):
        raise IndexError(f"to_index {to_index} out of range")

    el = entries[from_index]
    sldIdLst.remove(el)
    entries_after = list(sldIdLst)
    if to_index >= len(entries_after):
        sldIdLst.append(el)
    else:
        entries_after[to_index].addprevious(el)


def delete_slide(prs, slide_index: int) -> None:
    """Delete a slide by 0-based index.

    Removes both the slide relationship and the ``<p:sldId>`` entry.
    """
    slide = prs.slides[slide_index]
    rId = prs.part.relate_to(slide.part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide")

    pres_elm = prs.part._element
    sldIdLst = pres_elm.find("p:sldIdLst", NSMAP)
    for sldId in sldIdLst:
        if sldId.get(qn("r:id")) == rId:
            sldIdLst.remove(sldId)
            break


# ═══════════════════════════════════════════════════════════════════════
#  Presentation Creation Helpers
# ═══════════════════════════════════════════════════════════════════════

def create_presentation(
    width: float = 13.333,
    height: float = 7.5,
) -> _Presentation:
    """Create a blank widescreen presentation."""
    prs = _Presentation()
    prs.slide_width = Inches(width)
    prs.slide_height = Inches(height)
    return prs


def _blank_slide(prs) -> object:
    """Add a blank slide and return it."""
    layout = prs.slide_layouts[6]  # Blank layout
    return prs.slides.add_slide(layout)


def _add_bg_rect(slide, color: str = "#1A237E") -> None:
    """Add a thin colored bar at the top of the slide."""
    from pptx.util import Inches, Emu

    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE.RECTANGLE
        Emu(0), Emu(0),
        Inches(13.333), Inches(0.5),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(color.lstrip("#"))
    shape.line.fill.background()


def _add_text(slide, text, left, top, width, height, size=18, bold=False, color="000000"):
    """Add a text box to the slide."""
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = RGBColor.from_string(color)
    return txBox


def add_title_slide(
    prs,
    title: str,
    subtitle: str = "",
    author: str = "",
    date: str = "",
) -> object:
    """Add a title slide with optional subtitle, author, date."""
    slide = _blank_slide(prs)
    _add_bg_rect(slide)
    _add_text(slide, title, 1, 2, 11, 1.2, size=28, bold=True, color="1A237E")
    if subtitle:
        _add_text(slide, subtitle, 1, 3.3, 11, 0.8, size=16, color="424242")
    if author:
        _add_text(slide, author, 1, 5.5, 5, 0.4, size=14, color="757575")
    if date:
        _add_text(slide, date, 1, 6.0, 5, 0.4, size=12, color="9E9E9E")
    return slide


def add_section_slide(prs, title: str, subtitle: str = "") -> object:
    """Add a section divider slide."""
    slide = _blank_slide(prs)
    _add_bg_rect(slide, "#283593")
    _add_text(slide, title, 1, 2.8, 11, 1, size=28, bold=True, color="1A237E")
    if subtitle:
        _add_text(slide, subtitle, 1, 4.0, 11, 0.6, size=16, color="616161")
    return slide


def add_content_slide(
    prs,
    title: str,
    bullets: list[str] | None = None,
    body: str = "",
) -> object:
    """Add a text content slide with title and bullet points or body text."""
    slide = _blank_slide(prs)
    _add_bg_rect(slide)
    _add_text(slide, title, 0.5, 0.05, 12, 0.45, size=20, bold=True, color="FFFFFF")

    content = body if body else "\n".join(f"  {b}" for b in (bullets or []))
    if content:
        _add_text(slide, content, 0.8, 0.8, 11.5, 5.5, size=14, color="212121")
    return slide


def add_image_slide(
    prs,
    title: str,
    image_path: str,
    notes: str = "",
    img_left: float = 1.5,
    img_top: float = 1.0,
    img_width: float = 10.0,
) -> object:
    """Add a slide with a single centered image."""
    slide = _blank_slide(prs)
    _add_bg_rect(slide)
    _add_text(slide, title, 0.5, 0.05, 12, 0.45, size=20, bold=True, color="FFFFFF")
    slide.shapes.add_picture(
        image_path, Inches(img_left), Inches(img_top), Inches(img_width)
    )
    if notes:
        set_notes(slide, notes)
    return slide


def add_two_image_slide(
    prs,
    title: str,
    img_left_path: str,
    img_right_path: str,
    label_left: str = "",
    label_right: str = "",
    notes: str = "",
) -> object:
    """Add a slide with two images side by side."""
    slide = _blank_slide(prs)
    _add_bg_rect(slide)
    _add_text(slide, title, 0.5, 0.05, 12, 0.45, size=20, bold=True, color="FFFFFF")

    slide.shapes.add_picture(img_left_path, Inches(0.3), Inches(1.2), Inches(6.0))
    slide.shapes.add_picture(img_right_path, Inches(6.8), Inches(1.2), Inches(6.0))

    if label_left:
        _add_text(slide, label_left, 0.3, 0.65, 6, 0.4, size=13, bold=True, color="424242")
    if label_right:
        _add_text(slide, label_right, 6.8, 0.65, 6, 0.4, size=13, bold=True, color="424242")

    if notes:
        set_notes(slide, notes)
    return slide


# ═══════════════════════════════════════════════════════════════════════
#  Audit & Inspection
# ═══════════════════════════════════════════════════════════════════════

def extract_slide_info(slide, index: int) -> dict:
    """Extract structured info from a single slide."""
    texts = []
    images = 0
    page_num = None

    for shape in slide.shapes:
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                t = para.text.strip()
                if t:
                    if (
                        t.isdigit()
                        and len(t) <= 3
                        and hasattr(shape, "left")
                        and shape.left == _PN_LEFT
                    ):
                        page_num = int(t)
                    else:
                        texts.append(t)
        if shape.shape_type == 13:
            images += 1

    notes = get_notes(slide)

    return {
        "index": index,
        "slide_number": index + 1,
        "title": texts[0] if texts else "",
        "texts": texts,
        "image_count": images,
        "has_notes": bool(notes),
        "notes_length": len(notes),
        "page_number": page_num,
    }


def audit_presentation(prs) -> dict:
    """Audit a presentation and return a structured report.

    Returns a dict with keys: ``slides``, ``issues``.
    Each issue has ``severity`` (critical/medium/minor), ``slide``, ``message``.
    """
    slides_info = []
    issues = []

    for i, slide in enumerate(prs.slides):
        info = extract_slide_info(slide, i)
        slides_info.append(info)

    # Check for missing notes
    for info in slides_info:
        if not info["has_notes"] and info["image_count"] > 0:
            issues.append({
                "severity": "medium",
                "slide": info["slide_number"],
                "message": f"Slide has {info['image_count']} image(s) but no speaker notes",
            })

    # Check for orphan slides (images only, no text, no notes)
    for info in slides_info:
        if info["image_count"] > 0 and not info["texts"] and not info["has_notes"]:
            issues.append({
                "severity": "medium",
                "slide": info["slide_number"],
                "message": "Orphan slide: images only, no text or notes",
            })

    # Check page number sequence
    numbered = [(info["slide_number"], info["page_number"])
                for info in slides_info if info["page_number"] is not None]
    for j in range(1, len(numbered)):
        prev_pn = numbered[j - 1][1]
        curr_pn = numbered[j][1]
        if curr_pn <= prev_pn:
            issues.append({
                "severity": "minor",
                "slide": numbered[j][0],
                "message": f"Page number {curr_pn} <= previous {prev_pn} (duplicate or out of order)",
            })

    # Check for missing page numbers
    for info in slides_info:
        if info["page_number"] is None and info["slide_number"] > 1:
            issues.append({
                "severity": "minor",
                "slide": info["slide_number"],
                "message": "Missing page number",
            })

    return {"slides": slides_info, "issues": issues}


# ═══════════════════════════════════════════════════════════════════════
#  Internal utilities
# ═══════════════════════════════════════════════════════════════════════

def _clear_text_frame(tf) -> None:
    """Clear all text from a text frame."""
    for para in tf.paragraphs:
        for run in para.runs:
            run.text = ""
