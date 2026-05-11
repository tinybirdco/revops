"""
Reusable helpers for building Tinybird-themed PPTX decks.

Usage:
    from slide_helpers import *
    tmpl = Presentation(TEMPLATE_PATH)
    dst  = Presentation(TEMPLATE_PATH)
    clear_slides(dst)
    slide = copy_template_slide(tmpl, 3, dst)
    set_shape_text(find_shape_by_text(slide, "analytics backend"), [("My Title", 60, True, WHITE)])
    dst.save("output.pptx")
"""

import copy
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from lxml import etree

import os as _os
_PACK_DIR     = _os.path.dirname(_os.path.abspath(__file__))
TEMPLATE_PATH = _os.path.join(_PACK_DIR, "2025 Master Template Deck — SHARED (1).pptx")
FONT          = "Roboto"
BOLD          = False   # Template uses no bold — always Normal weight

# ── Colours (Tinybird 2025 palette) ──────────────────────────────────────────
# Extracted directly from master template XML.
# Palette: Black, White, Green, and two greys — nothing else.
GREEN      = RGBColor(0x27, 0xF7, 0x95)  # #27F795 — primary accent
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)  # #FFFFFF — primary text
BLACK      = RGBColor(0x0A, 0x0A, 0x0A)  # #0A0A0A — slide background
GRAY       = RGBColor(0xA0, 0xA0, 0xA0)  # #A0A0A0 — secondary / muted text
GRAY_LIGHT = RGBColor(0xF8, 0xF9, 0xFA)  # #F8F9FA — near-white, subtle fills
GRAY_DARK  = RGBColor(0x22, 0x22, 0x22)  # #222222 — card / box backgrounds

COLOR_MAP = {
    "green":      GREEN,
    "white":      WHITE,
    "black":      BLACK,
    "gray":       GRAY,
    "gray_light": GRAY_LIGHT,
    "gray_dark":  GRAY_DARK,
}

def I(x): return Inches(x)
def P(x): return Pt(x)


# ── Slide management ──────────────────────────────────────────────────────────

def clear_slides(prs):
    """Remove all slides from a presentation (keeps theme/fonts)."""
    REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    xml_slides = prs.slides._sldIdLst
    for sldId_el in list(xml_slides):
        rId = sldId_el.get(f'{{{REL_NS}}}id')
        xml_slides.remove(sldId_el)
        if rId:
            try:
                prs.part.drop_rel(rId)
            except Exception:
                pass


def copy_template_slide(tmpl_prs, src_idx, dst_prs, strip_pics=True):
    """Copy slide src_idx from tmpl_prs into dst_prs, remapping media relationships.

    strip_pics=True (default): removes all <pic> elements after copying so template
    stock photos don't bleed through. Pass False only for diagram/image slides where
    the picture IS the content.
    """
    src = tmpl_prs.slides[src_idx]
    blank = dst_prs.slide_layouts[-1]
    dst = dst_prs.slides.add_slide(blank)

    rId_map = {}
    for old_rId, rel in src.part.rels.items():
        try:
            if rel.is_external:
                new_rId = dst.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            else:
                new_rId = dst.part.relate_to(rel.target_part, rel.reltype)
            rId_map[old_rId] = new_rId
        except Exception:
            pass

    def remap(xml_str):
        for o, n in rId_map.items():
            xml_str = xml_str.replace(f'r:id="{o}"', f'r:id="{n}"')
            xml_str = xml_str.replace(f'r:embed="{o}"', f'r:embed="{n}"')
        return xml_str

    src_tree = src.shapes._spTree
    new_tree = etree.fromstring(remap(etree.tostring(src_tree, encoding='unicode')))
    dst_tree = dst.shapes._spTree

    for child in list(dst_tree):
        dst_tree.remove(child)
    for key in list(dst_tree.attrib.keys()):
        del dst_tree.attrib[key]
    for key, val in new_tree.attrib.items():
        dst_tree.set(key, val)
    for child in new_tree:
        dst_tree.append(copy.deepcopy(child))

    src_cSld = src._element.find(qn('p:cSld'))
    if src_cSld is not None:
        src_bg = src_cSld.find(qn('p:bg'))
        if src_bg is not None:
            new_bg = etree.fromstring(remap(etree.tostring(src_bg, encoding='unicode')))
            dst_cSld = dst._element.find(qn('p:cSld'))
            old_bg = dst_cSld.find(qn('p:bg'))
            if old_bg is not None:
                dst_cSld.remove(old_bg)
            dst_cSld.insert(0, new_bg)

    if strip_pics:
        # Strip only large pics (background/decorative photos).
        # Keep small ones — the Tinybird logo is ~0.88" × 0.20" bottom-right.
        # Threshold: remove if width > 2" OR height > 1".
        EMU = 914400
        NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
        for el in list(dst.shapes._spTree):
            tag = el.tag.split('}')[-1] if '}' in el.tag else el.tag
            if tag != 'pic':
                continue
            xfrm = el.find(f'.//{{{NS_A}}}xfrm')
            if xfrm is None:
                dst.shapes._spTree.remove(el)
                continue
            ext = xfrm.find(f'{{{NS_A}}}ext')
            if ext is None:
                dst.shapes._spTree.remove(el)
                continue
            w_in = int(ext.get('cx', 0)) / EMU
            h_in = int(ext.get('cy', 0)) / EMU
            if w_in > 2.0 or h_in > 1.0:
                dst.shapes._spTree.remove(el)

    return dst


# ── Shape helpers ─────────────────────────────────────────────────────────────

def find_shape_by_text(slide, needle):
    """Return the first shape whose text contains needle (case-insensitive)."""
    needle_l = needle.lower()
    for s in slide.shapes:
        if s.has_text_frame and needle_l in s.text_frame.text.lower():
            return s
    return None


def _apply_run_fmt(run, size, bold, color):
    """Apply font name, size, bold, color directly on the XML rPr to bypass inheritance."""
    run.font.name = FONT
    run.font.size = P(size)
    if color:
        run.font.color.rgb = color
    # Set bold directly on rPr so template paragraph-level defaults don't override it
    rPr = run._r.get_or_add_rPr()
    rPr.set('b', '1' if bold else '0')


def set_shape_text(shape, paragraphs):
    """
    Replace shape text with a list of (text, size_pt, bold, RGBColor|None) tuples.
    One tuple = one paragraph. Uses FONT (Roboto) on every run.
    """
    if shape is None:
        return
    tf = shape.text_frame
    tf.word_wrap = True
    for p in tf.paragraphs:
        for r in p.runs:
            r.text = ''
    for i, (text, size, bold, color) in enumerate(paragraphs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if i == 0:
            p.clear()
        if text:
            run = p.add_run()
            run.text = text
            _apply_run_fmt(run, size, bold, color)


def remove_shape(slide, needle):
    """Remove first shape whose text contains needle."""
    s = find_shape_by_text(slide, needle)
    if s:
        sp = s._element
        sp.getparent().remove(sp)


def remove_images(slide):
    """Remove all picture shapes from a slide."""
    for el in list(slide.shapes._spTree):
        tag = el.tag.split('}')[-1] if '}' in el.tag else el.tag
        if tag == 'pic':
            slide.shapes._spTree.remove(el)


# ── Drawing helpers ───────────────────────────────────────────────────────────

def txtbox(slide, text, l, t, w, h, size=12, bold=False, color=WHITE,
           align=PP_ALIGN.LEFT, italic=False):
    """Add a Roboto text box at position (l, t) inches with size (w, h) inches."""
    box = slide.shapes.add_textbox(I(l), I(t), I(w), I(h))
    tf  = box.text_frame
    tf.word_wrap = True
    p   = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text        = text
    run.font.italic = italic
    _apply_run_fmt(run, size, bold, color)
    return box


def rect(slide, l, t, w, h, fill, no_line=True):
    """Add a filled rectangle at position (l, t) inches with size (w, h) inches."""
    s = slide.shapes.add_shape(1, I(l), I(t), I(w), I(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    s.line.fill.background()
    return s


# ── Layout helpers ────────────────────────────────────────────────────────────

def dark_bg(slide):
    """Set solid black (#0A0A0A) background on a slide."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = BLACK


def footer(slide, date="", brand="Tinybird"):
    """Add standard footer: date (bottom-left) and brand (bottom-right)."""
    if date:
        txtbox(slide, date,  0.55, 5.305, 4.0, 0.28, size=7.5, color=GRAY)
    txtbox(slide, brand, 7.5, 5.305, 2.4, 0.28, size=7.5, color=GRAY)


def accent_bar(slide, color=None):
    """Add left green accent bar."""
    rect(slide, 0.0, 0.0, 0.12, 5.625, color or GREEN)


# ── Blank slide builder ───────────────────────────────────────────────────────

def blank_slide(dst_prs, date="", brand="Tinybird"):
    """Add a fully blank dark slide (for custom layouts)."""
    blank = dst_prs.slide_layouts[-1]
    slide = dst_prs.slides.add_slide(blank)
    dark_bg(slide)
    footer(slide, date, brand)
    return slide


# ── Save helpers ──────────────────────────────────────────────────────────────

def save_clean(prs, output_path):
    """Save presentation, deduplicating ZIP entries to avoid corruption."""
    import io
    import zipfile

    buf = io.BytesIO()
    prs.save(buf)

    buf.seek(0)
    clean = io.BytesIO()
    seen = set()
    with zipfile.ZipFile(buf, 'r') as zin:
        with zipfile.ZipFile(clean, 'w', zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename not in seen:
                    seen.add(info.filename)
                    zout.writestr(info, zin.read(info.filename))

    with open(output_path, 'wb') as f:
        f.write(clean.getvalue())

    print(f"Saved → {output_path}")
