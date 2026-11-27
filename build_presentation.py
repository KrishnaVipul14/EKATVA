# -*- coding: utf-8 -*-
"""
EKATVA AI — Premium Pitch Deck Builder
Creates: EKATVA_Entrepreneurship_Presentation.pptx
15 slides, 16:9, sophisticated deep-charcoal / copper-champagne design system.
Every slide includes detailed speaker notes (Vipul: 1-8, Mohan: 9-15).
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.dml import MSO_LINE, MSO_FILL
from pptx.oxml.ns import qn
import math

# ─────────────────────────── DESIGN TOKENS — Premium System ───────────────────────────
SLIDE_W = 13.333
SLIDE_H = 7.5

# Core Palette — Deep charcoal base, copper & champagne accents (executive premium)
CHARCOAL      = RGBColor(0x0A, 0x0C, 0x10)   # Near-black base
CHARCOAL_MID  = RGBColor(0x12, 0x15, 0x1C)   # Mid gradient
CHARCOAL_WARM = RGBColor(0x1A, 0x1E, 0x28)   # Warm gradient partner
CARD          = RGBColor(0x14, 0x18, 0x22)   # Card surface
CARD_HI       = RGBColor(0x1C, 0x22, 0x2E)   # Elevated card
BORDER        = RGBColor(0x2A, 0x30, 0x3E)   # Subtle border
BORDER_HI     = RGBColor(0x3A, 0x42, 0x52)   # Highlight border
COPPER        = RGBColor(0xC8, 0x7B, 0x3A)   # Primary accent — rich copper
COPPER_LIGHT  = RGBColor(0xE8, 0xA8, 0x6A)   # Lighter copper
COPPER_DARK   = RGBColor(0xA0, 0x5A, 0x28)   # Deep copper
CHAMPAGNE     = RGBColor(0xE8, 0xD8, 0xB8)   # Secondary accent — warm champagne
CHAMPAGNE_SOFT = RGBColor(0xF0, 0xE4, 0xD0)  # Soft champagne
CHAMPAGNE_DARK = RGBColor(0xC8, 0xB4, 0x90)  # Deep champagne
WHITE         = RGBColor(0xFF, 0xFF, 0xFF)
SOFT          = RGBColor(0xD8, 0xD0, 0xC0)   # Warm soft body text
MUTED         = RGBColor(0x9A, 0x90, 0x80)   # Warm muted text
MUTED2        = RGBColor(0x7A, 0x70, 0x60)   # More muted
IVORY         = RGBColor(0xFA, 0xF5, 0xEB)   # Warm ivory for highlights
EMERALD       = RGBColor(0x2E, 0xA0, 0x6A)   # Success/positive accent
EMERALD_LIGHT = RGBColor(0x5E, 0xC8, 0x8A)   # Light emerald
CORAL         = RGBColor(0xE8, 0x6A, 0x4A)   # Alert/negative accent
SLATE         = RGBColor(0x5A, 0x6A, 0x7A)   # Cool neutral for variety

# Typography — Distinctive, not generic
FONT_DISPLAY = "Calibri"         # Cross-platform, clean humanist sans
FONT_UI      = "Calibri"         # For UI elements
FONT_MONO    = "Consolas"        # For code/technical

prs = Presentation()
prs.slide_width  = Inches(SLIDE_W)
prs.slide_height = Inches(SLIDE_H)
BLANK = prs.slide_layouts[6]

# ─────────────────────────── HELPERS — Premium Visual Toolkit ───────────────────────────

def no_shadow(shape):
    try:
        shape.shadow.inherit = False
    except Exception:
        pass

def new_slide():
    return prs.slides.add_slide(BLANK)

def bg_gradient(slide, angle=125.0, stops=None):
    """Full-slide sophisticated gradient background with multiple stops."""
    if stops is None:
        stops = [(0.0, CHARCOAL), (0.35, CHARCOAL_MID), (0.65, CHARCOAL_WARM), (1.0, RGBColor(0x10, 0x13, 0x1A))]
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0,
                                Inches(SLIDE_W), Inches(SLIDE_H))
    no_shadow(sh)
    f = sh.fill
    f.gradient()
    # Manipulate gradient stops via XML for full control
    from lxml import etree
    sp = sh._element
    ns = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
    grad_fill = sp.find('.//a:gradFill', ns)
    if grad_fill is not None:
        gs_lst = grad_fill.find('a:gsLst', ns)
        if gs_lst is not None:
            # Clear existing stops
            for child in list(gs_lst):
                gs_lst.remove(child)
            # Add new stops
            for pos, color in stops:
                pos_int = int(pos * 100000)
                gs = etree.SubElement(gs_lst, '{http://schemas.openxmlformats.org/drawingml/2006/main}gs', pos=str(pos_int))
                srgb = etree.SubElement(gs, '{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr')
                b = bytes(color)
                srgb.set('val', '%02X%02X%02X' % (b[0], b[1], b[2]))
        # Set angle
        lin = grad_fill.find('a:lin', ns)
        if lin is not None:
            lin.set('ang', str(int(angle * 60000)))  # angle in 1/60000 degrees
    sh.line.fill.background()

def soft_glow(slide, cx, cy, r, color, alpha_pct=16):
    """True soft radial glow: radial gradient from colored alpha to fully transparent."""
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL,
        Inches(cx - r), Inches(cy - r), Inches(r * 2), Inches(r * 2))
    no_shadow(sh)
    sh.line.fill.background()
    sh.fill.gradient()
    spPr = sh._element.spPr
    grad_fill = spPr.find(qn('a:gradFill'))
    if grad_fill is None:
        return sh
    gs_lst = grad_fill.find(qn('a:gsLst'))
    if gs_lst is None:
        return sh
    for child in list(gs_lst):
        gs_lst.remove(child)
    hexv = '%02X%02X%02X' % tuple(bytes(color))
    # Center: colored with alpha. Edge: same color, alpha 0.
    for pos, alpha in [(0, alpha_pct * 1000), (100000, 0)]:
        gs = grad_fill.makeelement(qn('a:gs'), {'pos': str(pos)})
        gs_lst.append(gs)
        clr = gs.makeelement(qn('a:srgbClr'), {'val': hexv})
        gs.append(clr)
        a = clr.makeelement(qn('a:alpha'), {'val': str(alpha)})
        clr.append(a)
    # Switch linear gradient to radial path
    lin = grad_fill.find(qn('a:lin'))
    if lin is not None:
        grad_fill.remove(lin)
    path = grad_fill.makeelement(qn('a:path'), {'path': 'circle'})
    grad_fill.append(path)
    return sh

def bg_with_mesh(slide):
    """Premium background: gradient + subtle mesh glow + vignette."""
    # Base gradient — deep charcoal with warm undertones
    bg_gradient(slide, 125.0, [
        (0.0, CHARCOAL),
        (0.25, CHARCOAL_MID),
        (0.5, RGBColor(0x16, 0x1A, 0x24)),
        (0.75, CHARCOAL_WARM),
        (1.0, RGBColor(0x10, 0x13, 0x1A))
    ])
    # Atmospheric radial glows — copper & champagne warmth
    soft_glow(slide, 1.6, 2.2, 3.8, COPPER, 10)
    soft_glow(slide, 11.8, 5.6, 4.4, CHAMPAGNE, 8)
    soft_glow(slide, 6.6, 3.6, 5.2, RGBColor(0x3A, 0x2A, 0x1E), 12)
    # Bottom accent line — copper to champagne
    ln = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0),
                                Inches(SLIDE_H - 0.04),
                                Inches(SLIDE_W), Inches(0.04))
    no_shadow(ln)
    lf = ln.fill
    lf.gradient()
    from lxml import etree
    sp = ln._element
    ns = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
    grad_fill = sp.find('.//a:gradFill', ns)
    if grad_fill is not None:
        gs_lst = grad_fill.find('a:gsLst', ns)
        if gs_lst is not None:
            for child in list(gs_lst):
                gs_lst.remove(child)
            for pos, color in [(0.0, COPPER), (0.5, CHAMPAGNE), (1.0, COPPER_LIGHT)]:
                pos_int = int(pos * 100000)
                gs = etree.SubElement(gs_lst, '{http://schemas.openxmlformats.org/drawingml/2006/main}gs', pos=str(pos_int))
                srgb = etree.SubElement(gs, '{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr')
                b = bytes(color)
                srgb.set('val', '%02X%02X%02X' % (b[0], b[1], b[2]))
    ln.line.fill.background()

def bg_title_slide(slide):
    """Special background for title slide with rings and depth."""
    bg_gradient(slide, 135.0, [
        (0.0, CHARCOAL),
        (0.2, RGBColor(0x0E, 0x11, 0x18)),
        (0.5, RGBColor(0x18, 0x1C, 0x26)),
        (0.8, CHARCOAL_WARM),
        (1.0, RGBColor(0x0E, 0x11, 0x16))
    ])
    # Atmospheric corner glows first (behind rings) — copper warmth
    soft_glow(slide, 1.2, 1.0, 3.4, COPPER, 10)
    soft_glow(slide, 12.2, 1.0, 3.2, CHAMPAGNE, 8)
    soft_glow(slide, 0.8, 7.0, 3.0, COPPER_DARK, 8)
    soft_glow(slide, 12.4, 6.8, 3.2, COPPER, 7)
    # Concentric rings — warm metallic tones
    for d, col, w in [
        (5.8, RGBColor(0x4A, 0x35, 0x20), 0.8),
        (8.5, RGBColor(0x3A, 0x2A, 0x1A), 0.6),
        (11.2, RGBColor(0x2A, 0x1E, 0x12), 0.4)
    ]:
        ring = slide.shapes.add_shape(MSO_SHAPE.OVAL,
            Inches(SLIDE_W/2 - d/2), Inches(3.1 - d/2),
            Inches(d), Inches(d))
        no_shadow(ring)
        ring.fill.background()
        ring.line.color.rgb = col
        ring.line.width = Pt(w)
    # Bottom accent line
    ln = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0),
                                Inches(SLIDE_H - 0.04),
                                Inches(SLIDE_W), Inches(0.04))
    no_shadow(ln)
    ln.fill.gradient()
    sp = ln._element
    grad_fill = sp.find('.//' + qn('a:gradFill'))
    if grad_fill is not None:
        gs_lst = grad_fill.find(qn('a:gsLst'))
        if gs_lst is not None:
            for child in list(gs_lst):
                gs_lst.remove(child)
            for pos, color in [(0.0, COPPER), (0.5, CHAMPAGNE), (1.0, COPPER_LIGHT)]:
                gs = gs_lst.makeelement(qn('a:gs'), {'pos': str(int(pos * 100000))})
                gs_lst.append(gs)
                srgb = gs.makeelement(qn('a:srgbClr'), {'val': '%02X%02X%02X' % tuple(bytes(color))})
                gs.append(srgb)
    ln.line.fill.background()

def tx(slide, x, y, w, h, paras, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, wrap=True):
    """Enhanced text box with full control."""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, 0)
    for i, d in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = d.get("align", align)
        if d.get("space_before"):
            p.space_before = Pt(d["space_before"])
        p.space_after = Pt(d.get("space_after", 2))
        if d.get("line"):
            p.line_spacing = Pt(d["line"]) if d["line"] > 10 else d["line"]
        r = p.add_run()
        r.text = d["text"]
        r.font.name = d.get("font", FONT_DISPLAY)
        r.font.size = Pt(d.get("size", 12))
        r.font.color.rgb = d.get("color", WHITE)
        r.font.bold = d.get("bold", False)
        r.font.italic = d.get("italic", False)
        if d.get("kerning"):
            r.font.kerning = Pt(d["kerning"])
    return box

def card_premium(slide, x, y, w, h, fill=CARD, line=BORDER, radius=0.12,
                 line_w=1.0, glow=False, glow_color=COPPER):
    """Premium card with optional glow effect."""
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x),
                                Inches(y), Inches(w), Inches(h))
    no_shadow(sh)
    try:
        sh.adjustments[0] = radius
    except Exception:
        pass
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(line_w)
    if glow:
        # Add subtle outer glow via duplicate larger shape behind
        glow_sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(x - 0.03), Inches(y - 0.03), Inches(w + 0.06), Inches(h + 0.06))
        no_shadow(glow_sh)
        try:
            glow_sh.adjustments[0] = radius + 0.01
        except Exception:
            pass
        glow_sh.fill.solid()
        glow_sh.fill.fore_color.rgb = glow_color
        glow_sh.line.fill.background()
        # Move glow behind main card
        slide.shapes._spTree.remove(glow_sh._element)
        slide.shapes._spTree.insert(0, glow_sh._element)
    return sh

def card_glass(slide, x, y, w, h, border=BORDER_HI, radius=0.12):
    """Glassmorphism card — subtle translucent effect."""
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x),
                                Inches(y), Inches(w), Inches(h))
    no_shadow(sh)
    try:
        sh.adjustments[0] = radius
    except Exception:
        pass
    # Simulated glass: very dark with subtle border
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor(0x0C, 0x0E, 0x12)
    sh.line.color.rgb = border
    sh.line.width = Pt(1.2)
    return sh

def chip_premium(slide, x, y, w, h, text, size=12, color=WHITE, fill=CARD,
                 line=BORDER, bold=True, italic=False, align=PP_ALIGN.CENTER, radius=0.25,
                 sub=None, sub_size=9.5, sub_color=MUTED, font=FONT_UI, icon=None):
    c = card_premium(slide, x, y, w, h, fill=fill, line=line, radius=radius)
    tf = c.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for m in ("margin_left", "margin_right"):
        setattr(tf, m, Inches(0.12))
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    if icon:
        r = p.add_run()
        r.text = icon + " "
        r.font.name = font
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = color
    r = p.add_run()
    r.text = text
    r.font.name = font
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    if sub:
        p2 = tf.add_paragraph()
        p2.alignment = align
        p2.space_before = Pt(2)
        r2 = p2.add_run()
        r2.text = sub
        r2.font.name = font
        r2.font.size = Pt(sub_size)
        r2.font.color.rgb = sub_color
    return c

def conn(slide, x1, y1, x2, y2, color=MUTED, w=1.0, dash=None, start_arrow=False, end_arrow=False):
    cn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1),
                                    Inches(y1), Inches(x2), Inches(y2))
    cn.line.color.rgb = color
    cn.line.width = Pt(w)
    if dash:
        cn.line.dash_style = dash
    if start_arrow:
        cn.line.begin_arrow_style = 3  # Triangle
    if end_arrow:
        cn.line.end_arrow_style = 3
    no_shadow(cn)
    return cn

def circle_premium(slide, cx, cy, d, text=None, size=12, fill=None, line=COPPER,
                   bold=True, color=WHITE, font=FONT_DISPLAY, glow=False):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - d / 2),
                                Inches(cy - d / 2), Inches(d), Inches(d))
    no_shadow(sh)
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(1.5)
    if glow and fill is not None and line is not None:
        g = slide.shapes.add_shape(MSO_SHAPE.OVAL,
            Inches(cx - d/2 - 0.04), Inches(cy - d/2 - 0.04),
            Inches(d + 0.08), Inches(d + 0.08))
        no_shadow(g)
        g.fill.background()
        g.line.color.rgb = line
        g.line.width = Pt(0.8)
        slide.shapes._spTree.remove(g._element)
        slide.shapes._spTree.insert(slide.shapes._spTree.index(sh._element), g._element)
    if text is not None:
        tf = sh.text_frame
        tf.word_wrap = False
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
            setattr(tf, m, 0)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = text
        r.font.name = font
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
    return sh

def header_premium(slide, num_label, title, subtitle=None, accent_color=COPPER):
    # Slide number chip
    w_ = min(4.6, 0.1 * len(num_label) + 0.5)
    chip_premium(slide, 0.55, 0.30, w_, 0.34, num_label, size=10, color=accent_color,
                 fill=None, line=accent_color, bold=True, radius=0.4)
    # Title
    tx(slide, 0.55, 0.74, 11.8, 0.72,
       [dict(text=title, size=29, color=WHITE, bold=True, font=FONT_DISPLAY, kerning=0.5)])
    # Accent bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.58),
                                 Inches(1.46), Inches(1.0), Inches(0.05))
    no_shadow(bar)
    bar.fill.solid()
    bar.fill.fore_color.rgb = accent_color
    bar.line.fill.background()
    # Subtitle — sits on the bar line, right of the accent bar, ends above content
    if subtitle:
        tx(slide, 1.75, 1.36, 10.6, 0.32,
           [dict(text=subtitle, size=12, color=MUTED, italic=True, font=FONT_UI)],
           align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)

def footer_premium(slide, num, total=15):
    tx(slide, 0.55, 7.05, 7.0, 0.35,
       [dict(text="EKATVA AI  •  Many Apps. One Intelligence.", size=8.5,
             color=MUTED2, font=FONT_UI)])
    tx(slide, 11.8, 7.05, 1.0, 0.35,
       [dict(text=f"{num:02d} / {total}", size=8.5, color=MUTED2, font=FONT_UI)],
       align=PP_ALIGN.RIGHT)

def arrow_right_premium(slide, x, y, w, h, fill=COPPER, glow=False):
    sh = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y),
                                Inches(w), Inches(h))
    no_shadow(sh)
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.fill.background()
    if glow:
        g = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW,
            Inches(x - 0.02), Inches(y - 0.02), Inches(w + 0.04), Inches(h + 0.04))
        no_shadow(g)
        g.fill.solid()
        g.fill.fore_color.rgb = fill
        g.line.fill.background()
        slide.shapes._spTree.remove(g._element)
        slide.shapes._spTree.insert(slide.shapes._spTree.index(sh._element), g._element)
    return sh

def arrow_down_premium(slide, x, y, w, h, fill=MUTED):
    sh = slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(x), Inches(y),
                                Inches(w), Inches(h))
    no_shadow(sh)
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.fill.background()
    return sh

def logo_mark_premium(slide, cx, cy, scale=1.0, hub_text="EKATVA"):
    """Premium geometric unity mark with glow and depth."""
    d_node = 0.62 * scale
    d_hub = 1.55 * scale
    R = 1.55 * scale
    labels = ["Mail", "Cal", "Notes", "Chat", "Drive"]
    label_colors = [COPPER, CHAMPAGNE, EMERALD, COPPER_LIGHT, CHAMPAGNE_SOFT]
    for i in range(5):
        a = math.radians(-90 + i * 72)
        nx, ny = cx + R * math.cos(a), cy + R * math.sin(a)
        # Connection line with gradient feel
        conn(slide, cx + (d_hub / 2) * math.cos(a), cy + (d_hub / 2) * math.sin(a),
             nx - (d_node / 2) * math.cos(a), ny - (d_node / 2) * math.sin(a),
             color=label_colors[i], w=1.5)
        # Node with label
        circle_premium(slide, nx, ny, d_node, labels[i], size=int(8.5 * scale + 2),
                       fill=CARD, line=label_colors[i], color=SOFT, glow=True)
    # Central hub
    hub = circle_premium(slide, cx, cy, d_hub, None, fill=CARD_HI, line=COPPER, glow=True)
    tf = hub.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, 0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = hub_text
    r.font.name = FONT_DISPLAY
    r.font.size = Pt(int(16 * scale + 2))
    r.font.bold = True
    r.font.color.rgb = WHITE
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.space_before = Pt(1)
    r2 = p2.add_run()
    r2.text = "ONE CORE"
    r2.font.name = FONT_UI
    r2.font.size = Pt(int(8 * scale + 2))
    r2.font.color.rgb = COPPER
    return hub

def fade_transition(slide, speed="slow"):
    try:
        from lxml import etree
        sld = slide._element
        el = etree.SubElement(
            sld, "{http://schemas.openxmlformats.org/presentationml/2006/main}transition")
        el.set("spd", speed)
        etree.SubElement(el, "{http://schemas.openxmlformats.org/presentationml/2006/main}fade")
        clr = sld.find("{http://schemas.openxmlformats.org/presentationml/2006/main}clrMapOvr")
        if clr is not None:
            clr.addnext(el)
    except Exception:
        pass

def notes(slide, text):
    tf = slide.notes_slide.notes_text_frame
    tf.text = text

def bullets_premium(slide, x, y, w, h, items, size=13, color=SOFT, gap=8,
                    marker="●  ", marker_color=COPPER, line=1.2, font=FONT_UI, bold_first=False):
    paras = []
    for it in items:
        d = dict(text=marker + it, size=size, color=color,
                 space_after=gap, line=line, font=font)
        if bold_first and ":" in it:
            # We'll handle bold prefix in a more sophisticated way
            pass
        paras.append(d)
    tx(slide, x, y, w, h, paras)

def bullet_rich(slide, x, y, w, h, items, size=12.5, color=SOFT, gap=6,
                marker="●  ", marker_color=COPPER, line=1.15, font=FONT_UI):
    """Rich bullets with bold prefix before colon."""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, 0)
    for i, it in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(gap)
        p.line_spacing = Pt(size * line)
        # Marker
        r = p.add_run()
        r.text = marker
        r.font.name = font
        r.font.size = Pt(size)
        r.font.color.rgb = marker_color
        r.font.bold = True
        # Text with bold prefix
        if ": " in it:
            prefix, rest = it.split(": ", 1)
            r2 = p.add_run()
            r2.text = prefix + ": "
            r2.font.name = font
            r2.font.size = Pt(size)
            r2.font.color.rgb = WHITE
            r2.font.bold = True
            r3 = p.add_run()
            r3.text = rest
            r3.font.name = font
            r3.font.size = Pt(size)
            r3.font.color.rgb = color
        else:
            r2 = p.add_run()
            r2.text = it
            r2.font.name = font
            r2.font.size = Pt(size)
            r2.font.color.rgb = color
    return box

def divider(slide, x, y, w, color=BORDER_HI, thickness=0.5):
    ln = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(thickness/72))
    no_shadow(ln)
    ln.fill.solid()
    ln.fill.fore_color.rgb = color
    ln.line.fill.background()
    return ln

def stat_card(slide, x, y, w, h, value, label, value_color=COPPER, label_color=MUTED, fill=CARD, line=BORDER):
    c = card_premium(slide, x, y, w, h, fill=fill, line=line, radius=0.1)
    tx(slide, x + 0.15, y + 0.15, w - 0.3, h * 0.55,
       [dict(text=value, size=24, color=value_color, bold=True, font=FONT_DISPLAY, align=PP_ALIGN.CENTER)],
       align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    tx(slide, x + 0.15, y + h * 0.55, w - 0.3, h * 0.4,
       [dict(text=label, size=10, color=label_color, font=FONT_UI, align=PP_ALIGN.CENTER)],
       align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return c

# ─────────────────────────── SPEAKER NOTES (unchanged) ───────────────────────────

N1 = """PRESENTER: VIPUL KRISHNA PANDEY (Slides 1-8)

1) WHAT THIS SLIDE MEANS
This is our opening slide. We welcome the audience, ask one relatable question, and introduce EKATVA AI as a proposed startup idea for our entrepreneurship project — not a launched company.

2) SPEAKING SCRIPT
"Good morning everyone. Before we begin, let me ask you one question — what if you never had to open 10 different apps to get your daily work done? Think about your own day. Gmail for email. Google Calendar for classes. WhatsApp for friends. Notion for notes. We keep switching between apps all day long. Our startup idea, EKATVA AI, attacks exactly this pain point. The word 'Ekatva' means oneness or unity — many things becoming one. Our tagline says it all: 'Many Apps. One Intelligence.' EKATVA is a proposed AI-powered Personal Digital Agent — one interface where you give one command, and AI does the work across your connected apps. I am Vipul Krishna Pandey, enrollment BTECH/15202/26. My teammate is Mohan Sharma, enrollment BTECH/15200/26, and we are presenting this idea under the guidance of Dr. R.S. Pandey."

3) TECHNICAL TERMS SIMPLY
- AI Agent: a program that does not just answer questions; it can plan steps and take actions on your behalf, with your permission.
- Personal Digital Agent: an assistant that works inside your apps and does small jobs for you.

4) EXAMPLE
If you say "organise my tomorrow", instead of you opening Calendar, email and notes apps yourself, EKATVA would prepare that plan in one go.

5) TRANSITION
"In the next slide, we will look closely at the problem everyone faces — our digital life is fragmented."

6) POSSIBLE FACULTY QUESTIONS
- Why the name EKATVA? (Sanskrit word for oneness/unity — many apps, one intelligence.)
- Is this an existing product? (No, it is a proposed concept and MVP plan, presented for this project.)"""

N2 = """PRESENTER: VIPUL KRISHNA PANDEY (Slides 1-8)

1) WHAT THIS SLIDE MEANS
This slide shows the core pain point: our digital life is fragmented. We use too many apps that do not talk to each other smoothly, so we waste time managing apps instead of doing real work.

2) SPEAKING SCRIPT
"Let me quickly summarise the problem in six points. First, we use far too many applications every single day. Second, we constantly switch between them — studies call this 'context switching', and every switch costs us focus. Third, because everything is scattered, important emails and deadlines actually get missed. Fourth, we manually copy things around — we type the same task into our notes, our calendar and our reminders. Fifth, these apps were never really designed to work together smoothly. And sixth, the result: people spend their time managing the apps rather than completing the actual work. If you look at the visual — a person standing in the middle of disconnected apps — that is honestly a picture of all of us."

3) TECHNICAL TERMS SIMPLY
- Context switching: moving your attention from one app to another again and again. It sounds small, but studies show it drains concentration.

4) EXAMPLE
Think of a student: syllabus in one app, deadline in a second app, notes in a third. Before even starting the assignment, 15 minutes of setup is gone.

5) TRANSITION
"So the problem is clear. Now let me show you our solution — One Intelligence, Multiple Applications."

6) POSSIBLE FACULTY QUESTIONS
- Is this really a big problem, or just a first-world inconvenience? (For students and professionals juggling 8-10 apps daily, productivity loss is real and measurable in hours per week.)
- Have you quantified the problem? (We plan to validate this through surveys in our user research; we are not claiming any market-size numbers today.)"""

N3 = """PRESENTER: VIPUL KRISHNA PANDEY (Slides 1-8)

1) WHAT THIS SLIDE MEANS
This slide introduces the solution: EKATVA as a single command interface that coordinates several connected applications and produces one result. It also clarifies the difference between a normal chatbot and an agent.

2) SPEAKING SCRIPT
"Our solution: EKATVA is a proposed AI-powered Personal Digital Agent. The idea is simple — a single interface where you type or speak one natural command. Behind the scenes, EKATVA coordinates the relevant connected applications, and you get one final result. The flow in the visual shows it: one interface, one command, multiple connected apps, coordinated execution, one result. Now, one important distinction. A chatbot is like a knowledgeable friend — you ask, it answers. An AI agent is like an assistant — you ask, and it actually does the job for you, step by step, with your permission. A chatbot can tell you how to organise your calendar. An agent like EKATVA would actually prepare that calendar for you — after showing you and asking for approval where needed. And EKATVA is proposed to be internet-connected: it can search the web for current information, browse pages safely, and answer with clickable source citations — so you always know where every fact came from."

3) TECHNICAL TERMS SIMPLY
- Natural-language command: speaking or typing in normal English, like 'organise my tomorrow', instead of clicking buttons or setting up workflows.
- Coordinated execution: the agent splits your request and runs the steps across different apps in the right order.

4) EXAMPLE
"Email my team the meeting summary" — a chatbot would draft text and stop. EKATVA would summarise, show you the draft, and send it from your email after your approval.

5) TRANSITION
"So how does one command actually turn into multiple completed tasks? Next slide: How EKATVA Works."

6) POSSIBLE FACULTY QUESTIONS
- Isn't this just a chatbot with extra steps? (No — a chatbot only replies with text; an agent plans, uses app integrations and performs authorised actions.)
- Who sees my data when the agent does this? (Only the user's own connected accounts, under permissions the user grants — covered in the challenges slide.)"""

N4 = """PRESENTER: VIPUL KRISHNA PANDEY (Slides 1-8)

1) WHAT THIS SLIDE MEANS
This slide walks through the working of EKATVA in 9 steps, plus a real-world example command, so the workflow is easy to visualise.

2) SPEAKING SCRIPT
"Let me walk you through how EKATVA would work, in plain steps. One — the user opens EKATVA. Two — gives a command by text or voice. Three — the AI understands the intention behind the words. Four — it breaks the request into smaller tasks. Five — it selects the relevant connected applications. Six — it checks permissions and prepares the actions. Seven — and this is important — the user approves any sensitive action first. Eight — the agent executes the supported tasks. Nine — EKATVA verifies what happened and reports the results clearly. Now look at the example on the right. The user says: 'Check my important emails, identify pending tasks, add them to Notion and organise my calendar for tomorrow.' Notice the approval step — nothing irreversible happens without the user's confirmation. Also notice that the agent now selects tools, apps and web sources as part of its planning, and once it finishes, it verifies what actually happened and shows cited sources next to each answer."

3) TECHNICAL TERMS SIMPLY
- Intent: what the user actually wants, even if the English is loose. 'Organise my tomorrow' means plan my schedule.
- Task planning: splitting a big request into small ordered steps.

4) EXAMPLE
The example command would trigger roughly: read authorised emails, list important items, propose tasks, populate Notion, then build tomorrow's schedule around free slots.

5) TRANSITION
"Since it can plan and act like this, the natural question is — what exactly can EKATVA do? Next slide."

6) POSSIBLE FACULTY QUESTIONS
- What if step 2 fails, e.g. the AI misunderstands? (The agent shows its plan in preview; the user can correct or cancel before anything executes.)
- Voice as well as text? (Yes, the design supports both — voice is simply converted to the same command input.)"""

N5 = """PRESENTER: VIPUL KRISHNA PANDEY (Slides 1-8)

1) WHAT THIS SLIDE MEANS
This slide markets the vision in four everyday categories: personal life, communication, student life and professional work. It clearly states these are proposed capabilities.

2) SPEAKING SCRIPT
"We have grouped EKATVA's proposed capabilities into four simple categories. Personal life: organise schedules, set reminders, manage daily plans. Communication: summarise important emails, prepare email replies, and identify urgent messages first. Student life: track assignments, organise study schedules, create task lists and manage deadlines. Professional work: organise meetings, coordinate tasks, prepare daily summaries and automate repetitive workflows. One honest disclaimer, which we feel is important: all of these are proposed capabilities. They depend on which integrations we support and what permissions each user grants. We are not claiming a finished product — this is what we would build towards, starting with the MVP. You will also notice two newer internet abilities in this vision: monitoring websites for changes, and summarising web pages with citations — the same principle as everything else: one command, cited results."

3) TECHNICAL TERMS SIMPLY
- Integration: an app officially connected to EKATVA through its approved interface (API), like Gmail being connected.
- Permissions: the specific rights a user gives, e.g. 'read my calendar' but not 'delete my emails'.

4) EXAMPLE
A student's morning command — 'summarise my urgent emails and show my deadlines this week' — would cover both the Communication and Student categories in one shot.

5) TRANSITION
"Behind these capabilities sits a technology stack. Don't worry — I will keep it simple. Next slide."

6) POSSIBLE FACULTY QUESTIONS
- Which of these is hardest to build? (Reliable multi-step planning is the hardest; single actions like creating a calendar event are more straightforward.)
- Will all apps be supported? (No — we start with official APIs like Gmail, Calendar and Notion, then expand.)"""

N6 = """PRESENTER: VIPUL KRISHNA PANDEY (Slides 1-8)

1) WHAT THIS SLIDE MEANS
This is our ONLY technology-stack slide. It shows the proposed stack in layers, explained in simple language so non-technical faculty can follow it.

2) SPEAKING SCRIPT
"Let me explain the proposed technology in one minute, layer by layer. At the top, the user-facing apps: React Native with Expo for the mobile app, and Next.js with React for the web app. Below that, the backend: Node.js with TypeScript and Fastify — this layer simply manages everything happening behind the scenes. Then the AI layer: OpenAI or Claude models to understand what the user means — and LangGraph, another technical term, which coordinates the agent's multi-step workflow, essentially the brain of the system that plans which step happens when. The data layer uses PostgreSQL with Prisma and a feature called pgvector that lets us store useful memory. The integrations layer uses OAuth 2.0 for secure authorised connections, standard REST APIs, and MCP — a common protocol for connecting tools. Next, the web and search layer: Tavily and Serper are professional web-search APIs — the agent can run multiple queries in parallel and rank results by relevance, credibility and freshness. Playwright is a browser-automation framework, so the agent can open pages, click through documentation and extract information on its own. And BullMQ also handles scheduled and recurring jobs — like monitoring a webpage for changes. And background jobs and deployment: Redis with BullMQ handle tasks that run in the background, and Docker with AWS, Railway or Vercel handle deployment. That is the entire stack in one picture."

3) TECHNICAL TERMS SIMPLY
- Backend: the server-side part users never see, which does the actual work.
- OAuth 2.0: the industry-standard 'Login with...' system — the user explicitly authorises EKATVA, and sensitive passwords are never shared.
- pgvector: a database feature used to store and retrieve meaningful context.
- Playwright: an open-source browser-automation tool — the agent can open, click, scroll and read pages safely in a sandbox.
- Background tasks: jobs like sending a summary that run without the user waiting.

4) EXAMPLE
The morning-email scenario flows through all layers: app command, backend receives it, AI model interprets, LangGraph plans, integrations execute, database records the history.

5) TRANSITION
"Technology aside, no startup exists in a vacuum — so let's honestly examine the existing market. Next slide."

6) POSSIBLE FACULTY QUESTIONS
- Why React Native and not Flutter? (React Native lets our team share knowledge with the React web side; the choice is proposed, not final.)
- Is AI expensive to run? (Yes — which is why our business model includes usage limits; discussed later.)
- Why LangGraph specifically? (It is a widely used orchestration framework for multi-step agent workflows with good community support.)"""

N7 = """PRESENTER: VIPUL KRISHNA PANDEY (Slides 1-8)

1) WHAT THIS SLIDE MEANS
An honest look at five real competitors — each is listed with what it already does well AND where it naturally falls short for an everyday personal assistant — followed by the unique position EKATVA would occupy.

2) SPEAKING SCRIPT
"We researched the market honestly, because a good idea must survive real competitors — so for each tool we looked at BOTH its strength and its gap. Zapier connects thousands of apps with reliable automation — its gap: users must manually build and maintain trigger-action workflows. n8n is flexible and open-source — but its node-based design is built for developers. ChatGPT already offers connected apps and actions — but it is a general chat product; it does not run daily briefings, monitor pages, or give a structured approval system for personal tasks. Lindy automates business workflows with AI assistants — but it is geared to business processes, not personal life. Power Automate is powerful and enterprise-grade — but office and IT oriented, with complex setup. Now our unique position on the right: no single tool today combines chatbot simplicity, agent actions, automation, personal memory, briefings, monitoring, learning and a transparent approval system in ONE everyday product. Each competitor covers one layer; EKATVA is designed to combine all the layers — free to start, and built students-and-professionals first. The fast-growing Deep Research category — Perplexity, ChatGPT and Gemini — validates the demand for autonomous, cited research assistants. We want to be clear and fair: these products already deliver overlapping capabilities, and we are not claiming they cannot do what we plan — our claim is about the combined everyday experience."

3) TECHNICAL TERMS SIMPLY
- Trigger-action workflow: a rule you set up yourself — 'when this email arrives, do that task'. Powerful, but setup is manual work.
- Power user: someone technical who enjoys configuring complex tools. Everyday users want results in minutes, not hours.

4) EXAMPLE
Setting up a Zapier 'important email becomes a task' workflow takes triggers, fields and testing. The same user in EKATVA just types: 'Important emails become tasks in Notion.'

5) TRANSITION
"Based on that positioning, here is what we would build EKATVA around — presented fairly. Next slide."

6) POSSIBLE FACULTY QUESTIONS
- Can't ChatGPT already do all this? (It supports connected actions, yes — but a unified personal command centre with proactive briefings, monitoring, structured approvals and learning memory is an experience gap we aim to fill better, not a claim that others cannot eventually.)
- What if Zapier adds AI assistants? (That validates the category; our defence is focus on the everyday Indian personal use-case, simplicity and price — and staying ahead on the combined experience.)
- Is this comparison fair? (It reflects each product's typical positioning — features vary and evolve, which we say on the slide itself.)"""

N8 = """PRESENTER: VIPUL KRISHNA PANDEY (Slides 1-8)

1) WHAT THIS SLIDE MEANS
Our proposed differentiation in seven points, plus a fair three-way comparison: a conventional chatbot, a workflow automation tool, and EKATVA.

2) SPEAKING SCRIPT
"Seven things we would build EKATVA around. One — a single command centre for everyday digital activities. Two — natural-language interaction, so users never have to manually build complex workflows. Three — coordination of tasks across connected apps. Four — personal context and preferences, always under user controls. Five — proactive reminders and daily briefings. Six — a transparent execution history, so users always see what the AI did. Seven — user approval before any sensitive action. And beyond those, two special strengths: the proposed agent can browse the web and run Deep Research — planning its own searches, verifying claims across independent sources and writing cited reports — and it can learn from documentation it reads, storing what it learned with its source and timestamp so it can use that knowledge in future tasks. On the right, a fair comparison. A conventional chatbot understands language but mostly stops at conversation — it does not take actions. A workflow automation tool does connect apps and take actions, but usually requires the user to build and maintain workflows manually. EKATVA is designed to combine both — understand the language and do the coordinated work — with transparency and approvals on top. Our line: EKATVA is not just about connecting apps. It is about making your digital life easier to manage."

3) TECHNICAL TERMS SIMPLY
- Proactive: the assistant reminds or suggests before you ask, e.g. a morning briefing.
- Execution history: a visible log of every action taken — what, when, in which app.

4) EXAMPLE
Ask 'send the report to my guide' — chatbot replies with advice; automation tool needs a pre-built rule; EKATVA would find the report, draft the email, show it and send after approval.

5) TRANSITION — HANDOVER
"This completes the product story. Now I would like to hand over to my teammate Mohan Sharma, who will take you through our target customers, MVP plan, business model and roadmap. Over to you, Mohan."

6) POSSIBLE FACULTY QUESTIONS
- Is the comparison fair to other products? (It groups typical products by category and notes that exact features vary; ChatGPT, for example, does support connected actions.)
- What stops a big player from copying you? (Execution speed, local relevance, focus on a specific everyday experience — and big players usually build broadly, not deep on one niche.)"""

N9 = """PRESENTER: MOHAN SHARMA (Slides 9-15)

1) WHAT THIS SLIDE MEANS
This slide defines who would actually use EKATVA — five segments — and marks our primary initial target: students and working professionals.

2) SPEAKING SCRIPT
"Thank you, Vipul. Good morning everyone. Let me now cover the business side, starting with customers. We see five natural segments. College students — they juggle assignments, deadlines and schedules, and want one place to manage it. Working professionals — they coordinate meetings, emails and daily tasks and hate app-hopping. Freelancers — they handle multiple clients, so communication and scheduling automation saves them real time. Entrepreneurs — they want one view of their business communication. And small business owners — who need simple automation without hiring technical staff. Our primary initial target is clear: students and working professionals who regularly use multiple digital applications. As a student team, we know this segment best — classmates around us are our first user-research pool, and professionals are close behind."

3) TECHNICAL TERMS SIMPLY
- Customer segment: a group of similar customers you design and market for.
- Initial target market: the segment you attack first before expanding.

4) EXAMPLE
A final-year student during placement season handles emails, interviews, deadlines and notes — an ideal first user for EKATVA.

5) TRANSITION
"Knowing the target, the next question is: what exactly do we build first? That brings us to the MVP."

6) POSSIBLE FACULTY QUESTIONS
- Why start with students? (We understand the segment, reach is cheap on campus, and students are heavy multi-app users and early adopters.)
- How large is each segment? (We will not quote market-size figures without proper research; validation via campus surveys is part of our plan.)
- Will professionals pay? (That is a hypothesis we would test with a free-first funnel and upgrade tracking.)"""

N10 = """PRESENTER: MOHAN SHARMA (Slides 9-15)

1) WHAT THIS SLIDE MEANS
This slide explains our realistic Minimum Viable Product — what would be in the first version — plus a practical demo scenario and its expected sequence.

2) SPEAKING SCRIPT
"MVP means Minimum Viable Product — the smallest useful version we would build first. Notice the wording on this slide: none of this is completed development. This is our proposed build plan. The MVP would include user registration and login; connecting Gmail, Google Calendar and Notion; a natural-language command interface; AI understanding of instructions; multi-step task planning; email summarisation; email reply preparation; calendar event creation; Notion task creation; a full execution history; and — again — approval before sensitive actions. We have also added two internet-first features to the MVP plan: a Deep Research mode — where the agent plans its own searches, studies sources and verifies claims before writing a report — and clickable web citations in every answer. Here is a practical demonstration scenario: 'Check my emails, find important tasks, add them to Notion and organise my calendar for tomorrow.' The expected sequence: read authorised emails, identify important tasks, prepare a task list, ask for approval, create the approved Notion tasks, review calendar slots, suggest or create an approved schedule, and finally display a summary. Thirteen features, one clear flow — ambitious but realistic with the stack Vipul showed."

3) TECHNICAL TERMS SIMPLY
- MVP: the smallest version that delivers the core value; you build it first, then improve with feedback.
- Execution history: a log showing exactly what the agent did and when — this builds trust.

4) EXAMPLE
If it reads three important emails — one assignment submission, one meeting invitation and one fee deadline — it would propose exactly three tasks and one calendar plan for approval.

5) TRANSITION
"A product needs a business engine. Next slide: how EKATVA would earn money."

6) POSSIBLE FACULTY QUESTIONS
- Can three students build this? (Not all 13 features at once — we would sequence them, starting with the email-to-Notion-calendar flow as the core demo. The stack we chose is starter-friendly.)
- How long would the MVP take? (Rough estimate, assuming a usable alpha in 3-5 months of focused part-time work; refined after a technical spike.)
- Which feature is cut first if time is short? (Voice input — it is a layer over text commands, not the core value.)"""

N11 = """PRESENTER: MOHAN SHARMA (Slides 9-15)

1) WHAT THIS SLIDE MEANS
Our proposed freemium business model with four illustrative plans — Free, Pro, Premium and Business/Team — with honest disclaimers that the prices are assumptions to validate.

2) SPEAKING SCRIPT
"How would EKATVA earn money? A freemium subscription model — free to start, paid for power. The proposed Free plan would give limited monthly AI tasks, 2-3 connected apps and basic automation — enough to experience the value. The proposed Pro plan at 299 rupees per month would unlock more connected applications, higher task limits, personal preferences and memory, and recurring workflows. The Premium plan at 699 rupees per month would add advanced multi-step workflows, proactive assistance and priority execution, with higher usage limits. A Business/Team plan would offer team workflows, shared automation and administrative controls, priced on request. One important note: these prices are proposed assumptions for the business plan. They would be validated through customer research and our actual AI infrastructure costs — because AI calls cost real money per task, pricing must cover them sustainably."

3) TECHNICAL TERMS SIMPLY
- Freemium: free forever version plus paid premium plans — the standard modern SaaS model.
- Recurring workflows: automations that run on a schedule, like a tasks-digest every evening.
- SaaS: software as a subscription service.

4) EXAMPLE
Like Spotify's model: the free tier creates the habit; heavy users get more convenience by paying. Our equivalent of 'heavy' is more apps connected and more AI tasks per month.

5) TRANSITION
"Plans only matter if users arrive. Next slide: how we would attract our first customers."

6) POSSIBLE FACULTY QUESTIONS
- Is Rs 299 justified when ChatGPT has free tiers? (ChatGPT's free tier is broad but general; we would pitch deep personal-workflow convenience — and the price itself is an assumption to test, not a commitment.)
- What is a unit's real cost? (Primarily AI API tokens per task plus hosting; we would instrument usage per user from day one to price profitably.)
- What if users expect everything free? (Usage limits and the experience of a successful automation drive the upgrade decision — validated through A/B tests.)"""

N12 = """PRESENTER: MOHAN SHARMA (Slides 9-15)

1) WHAT THIS SLIDE MEANS
Our three-phase marketing plan, from campus launch to professionals to small businesses — plus the five-stage customer journey.

2) SPEAKING SCRIPT
"Our customer acquisition plan has three phases. Phase 1 is the campus launch: college campus promotion, student ambassadors, live demonstrations, Instagram and LinkedIn content, and a referral programme. Live demos are our strongest weapon — watching one command create tasks and a calendar is a 'wow' moment. Phase 2 moves to freelancers and professionals: presence in productivity communities, short demonstration videos, and user testimonials once we actually have users. Phase 3 reaches small businesses with team subscriptions and partnerships with relevant service providers. At the bottom is the journey every user walks: awareness, free signup, the first successful automation — that is the magic moment — then regular usage, and finally a paid subscription. Our entire funnel is designed to engineer that first 'it actually worked' moment as early as possible."

3) TECHNICAL TERMS SIMPLY
- Referral programme: existing users invite friends, both get benefits — cheap, trusted growth.
- Conversion funnel: the path from 'heard about it' to 'paying customer'.

4) EXAMPLE
Student ambassadors demo EKATVA in the canteen queue; a classmate signs up free on the spot, connects Gmail and Notion, and runs the email-to-tasks command the same evening.

5) TRANSITION
"Of course, no plan survives reality without problems. Next slide: the honest challenges."

6) POSSIBLE FACULTY QUESTIONS
- What is the customer acquisition cost? (Not yet measured; campus-phase costs are mostly time and events, which is why they suit a student startup.)
- Why not paid ads first? (Paid ads before product-market fit waste money; communities and demos give honest feedback for free.)"""

N13 = """PRESENTER: MOHAN SHARMA (Slides 9-15)

1) WHAT THIS SLIDE MEANS
Real challenges a startup like this faces — privacy, AI mistakes, app restrictions, AI costs and user trust — with concrete proposed solutions for each.

2) SPEAKING SCRIPT
"Let me present the uncomfortable truths. One, privacy and security. Solution: OAuth authentication — that means the user explicitly authorises us through the app provider, we store encrypted tokens, we request only limited permissions, and we keep audit logs of every access. Two, AI mistakes. AI is not perfect, so: we verify actions, show clear execution previews before anything runs, and require user approval for sensitive actions. Three, application restrictions — some apps limit external access. Solution: start strictly with official APIs and supported integrations, not hacks. Four, AI operating costs — running AI models costs money on every task. Solution: usage limits, efficient models, and subscription plans that cover costs. Five, user trust — people must believe an AI can touch their email. Solution: a transparent activity history and full control over connected accounts. Six, web misinformation — the internet is full of wrong and outdated information. Solution: cross-verification across independent sources, citations with confidence scores, and a sandboxed browser that never touches private internal networks. One key point: connecting an email address or phone number does not automatically grant access to every application — each service needs its own separate authorised integration."

3) TECHNICAL TERMS SIMPLY
- OAuth: 'delegate limited access without sharing your password' — standard technology used by Google sign-in.
- Audit log: a private record of exactly who did what, when — for accountability.
- Sensitive action: anything hard to undo or private, like sending an email.

4) EXAMPLE
Before EKATVA sends any reply, the user sees: 'I will send this reply to Prof. Gupta — [draft] — approve or edit?' Nothing goes out silently.

5) TRANSITION
"And beyond the challenges, here is where we would take EKATVA in the long term — the roadmap."

6) POSSIBLE FACULTY QUESTIONS
- What if Gmail access is revoked by Google? (It is a real dependency risk; that is why official APIs, good standing and multi-provider choices matter.)
- Who can see user data? (Design principle: data stays with the user's own accounts and encrypted storage; no manual browsing, every access logged.)"""

N14 = """PRESENTER: MOHAN SHARMA (Slides 9-15)

1) WHAT THIS SLIDE MEANS
A realistic five-phase roadmap: from MVP, to more integrations, to a personal AI manager, to advanced automation, and finally a unified AI ecosystem.

2) SPEAKING SCRIPT
"Here is our roadmap, kept deliberately realistic. Phase 1 is the MVP you saw: Gmail, Google Calendar, Notion, and the basic AI agent. Phase 2, more integrations: expand supported applications, add website and GitHub repository monitoring, and scheduled research digests. Phase 3, the personal AI manager: deepen user context, remember preferences, actively learn from web documentation — with source and timestamp memory — and offer proactive reminders — the assistant becomes personal. Phase 4, advanced automation: deep browser automation with Playwright and approved device actions, only where it is technically and legally supported — we are aware there are legitimate limits here. Phase 5, the unified AI ecosystem: build toward a comprehensive personal digital agent — essentially, your entire digital world on one command. Notice the honest note on the timeline: phases 4 and 5 depend on external platforms and regulations. We are showing ambition, but we are not promising magic."

3) TECHNICAL TERMS SIMPLY
- Proactive reminders: the assistant tells you what matters before you ask, like a briefing.
- Device automation: letting the assistant perform approved steps inside apps or on the device — powerful, so it needs strict consent and legal care.

4) EXAMPLE
Phase 3 in real life: at 7 p.m. EKATVA reminds — 'tomorrow you have a submission and a seminar; shall I prepare both?'

5) TRANSITION
"And that brings us to the close: The Future Is Unified."

6) POSSIBLE FACULTY QUESTIONS
- Which phase has the biggest risk? (Phase 4 — device automation depends on platform rules; we have kept it exploratory on purpose.)
- What does 'unified ecosystem' mean concretely? (Growing integrations, memory and automation until one assistant reliably handles a user's whole day.)
- What is the timeline for Phase 1? (MVP alpha estimate: 3-5 months of focused work — an estimate, refined after the first technical prototype.)"""

N15 = """PRESENTER: MOHAN SHARMA (Slides 9-15)

1) WHAT THIS SLIDE MEANS
The closing slide: one memorable line, the brand, a thank-you, and the final thought that captures our motivation.

2) SPEAKING SCRIPT
"To conclude: today, we manage dozens of applications. Tomorrow, we should only need one intelligent assistant. That assistant is what EKATVA AI proposes to become — a Personal Digital Agent that brings Gmail, Calendar, Notion and more together behind one intelligent interface, where one command gets multiple authorised tasks done. Our final thought is one sentence: our goal is not to create another app that people have to manage. Our goal is to create an intelligent assistant that helps them manage everything else. Thank you very much — and we would both be happy to answer your questions."

3) TECHNICAL TERMS SIMPLY
- Authorised tasks: actions EKATVA performs only through integrations the user has explicitly approved, with sensitive steps confirmed by the user.

4) EXAMPLE
Recall the opening question — 10 apps a day. EKATVA's answer: one interface, one command, one intelligence.

5) CLOSING NOTE
Keep this slide on screen during Q&A; the tagline 'Many Apps. One Intelligence.' reinforces the brand until the session ends — Vipul joins for the joint Q&A.

6) POSSIBLE FACULTY QUESTIONS
- What would make you abandon this idea? (If user research shows neither students nor professionals care, or if authorised integrations are not technically workable — honest kill-criteria.)
- What is the single next step after today? (Start the MVP core prototype: Gmail to Notion task creation with approval, then validate on campus.)"""

NOTES = [N1, N2, N3, N4, N5, N6, N7, N8, N9, N10, N11, N12, N13, N14, N15]

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — TITLE SLIDE (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_title_slide(s)
fade_transition(s)

# Opening question — centered, elegant
tx(s, 0.8, 0.35, 11.7, 0.8,
   [dict(text="What if you never had to open 10 different apps", size=20, color=SOFT, italic=True, align=PP_ALIGN.CENTER),
    dict(text="to get your daily work done?", size=20, color=SOFT, italic=True, align=PP_ALIGN.CENTER, space_before=4)],
   anchor=MSO_ANCHOR.MIDDLE)

# Brand block — right side, premium
tx(s, 4.8, 1.8, 8.0, 1.2,
   [dict(text="EKATVA AI", size=62, color=WHITE, bold=True, font=FONT_DISPLAY, kerning=1.0, align=PP_ALIGN.LEFT)],
   anchor=MSO_ANCHOR.MIDDLE)
tx(s, 4.8, 3.0, 8.0, 0.6,
   [dict(text="Many Apps. One Intelligence.", size=22, color=COPPER, italic=True, bold=True, font=FONT_DISPLAY, align=PP_ALIGN.LEFT)],
   anchor=MSO_ANCHOR.MIDDLE)

# Category chip
chip_premium(s, 4.8, 3.75, 3.5, 0.44, "ENTREPRENEURSHIP  PRESENTATION", size=10.5,
             color=CHAMPAGNE_SOFT, fill=None, line=CHAMPAGNE_DARK, radius=0.5, bold=True)

# Logo mark — left side
logo_mark_premium(s, 2.5, 3.85, scale=1.0)

# Presenter cards — elegant glass style
card_glass(s, 4.8, 4.6, 3.8, 1.95, border=BORDER_HI, radius=0.1)
tx(s, 5.05, 4.75, 3.4, 1.7,
   [dict(text="PRESENTED BY", size=9.5, color=COPPER, bold=True, font=FONT_UI, space_after=6),
    dict(text="Vipul Krishna Pandey", size=14.5, color=WHITE, bold=True, font=FONT_DISPLAY, space_after=1),
    dict(text="BTECH/15202/26", size=10.5, color=MUTED, font=FONT_UI, space_after=7),
    dict(text="Mohan Sharma", size=14.5, color=WHITE, bold=True, font=FONT_DISPLAY, space_after=1),
    dict(text="BTECH/15200/26", size=10.5, color=MUTED, font=FONT_UI)],
   anchor=MSO_ANCHOR.TOP)

card_glass(s, 8.8, 4.6, 3.8, 1.95, border=BORDER_HI, radius=0.1)
tx(s, 9.05, 4.75, 3.4, 1.7,
   [dict(text="FACULTY GUIDE", size=9.5, color=COPPER, bold=True, font=FONT_UI, space_after=6),
    dict(text="Dr. R.S. Pandey", size=14.5, color=WHITE, bold=True, font=FONT_DISPLAY, space_after=4),
    dict(text="Entrepreneurship", size=11, color=MUTED, font=FONT_UI),
    dict(text="BTech Program", size=11, color=MUTED, font=FONT_UI)],
   anchor=MSO_ANCHOR.TOP)

# Disclaimer
tx(s, 4.8, 6.65, 7.8, 0.35,
   [dict(text="A proposed AI-powered Personal Digital Agent  —  startup concept, BTech entrepreneurship project",
         size=9.5, color=MUTED2, italic=True, font=FONT_UI)],
   anchor=MSO_ANCHOR.MIDDLE)

footer_premium(s, 1)
notes(s, N1)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — THE PROBLEM (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_with_mesh(s)
fade_transition(s)
header_premium(s, "SLIDE 02  —  THE PROBLEM", "Our Digital Life Is Fragmented",
               "Everyday reality: too many apps, too much switching, not enough getting done", COPPER)

# Left: Problem cards
card_premium(s, 0.55, 1.78, 6.3, 4.88, fill=CARD, line=BORDER, radius=0.12, glow=True, glow_color=CORAL)
bullet_rich(s, 0.95, 2.0, 5.5, 3.9, [
    "App Overload: We use 8–12 apps daily for basic work",
    "Context Switching: Every switch drains 20+ minutes of focus",
    "Missed Deadlines: Important items buried across silos",
    "Manual Sync: Copying tasks between Calendar, Notes, Email",
    "Broken Integrations: Apps don't talk to each other natively",
    "Managing Apps, Not Work: Time spent on tool management > actual output"
], size=13.5, gap=11, marker="▸  ", marker_color=CORAL)

# Bottom insight strip inside the card
divider(s, 0.95, 5.86, 5.5, color=BORDER, thickness=1)
tx(s, 0.95, 5.98, 5.5, 0.26,
   [dict(text="THE REAL COST", size=8, color=CORAL, bold=True, font=FONT_UI)])
tx(s, 0.95, 6.22, 5.5, 0.3,
   [dict(text="Time lost managing tools — instead of doing the work.", size=11.5,
         color=WHITE, italic=True, font=FONT_UI)])

# Right: Visual metaphor — person surrounded by disconnected apps
cx, cy = 9.9, 4.3
apps = ["Gmail", "Calendar", "Notion", "WhatsApp", "Zoom", "Drive"]
app_colors = [COPPER, CHAMPAGNE, EMERALD, COPPER, CHAMPAGNE_SOFT, COPPER_LIGHT]
pos = [(9.9, 2.4), (11.5, 3.2), (11.5, 5.0), (9.9, 5.8), (8.3, 5.0), (8.3, 3.2)]

# Dashed connection lines
for (x, y) in pos:
    conn(s, x, y, cx, cy, color=RGBColor(0x3A, 0x2A, 0x1A), w=1.0, dash=MSO_LINE.DASH)

# App nodes
for (x, y), name, col in zip(pos, apps, app_colors):
    circle_premium(s, x, y, 1.0, name, size=10, fill=CARD, line=col, color=SOFT, glow=True)

# Center: YOU
circle_premium(s, cx, cy, 1.3, "YOU", size=13, fill=CARD_HI, line=CORAL, color=WHITE, glow=True)

# Insight text
tx(s, 8.1, 6.5, 3.6, 0.4,
   [dict(text="Apps work separately.  You do the connecting.", size=10.5, color=CORAL, italic=True, align=PP_ALIGN.CENTER)],
   align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

footer_premium(s, 2)
notes(s, N2)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — SOLUTION (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_with_mesh(s)
fade_transition(s)
header_premium(s, "SLIDE 03  —  OUR SOLUTION", "One Intelligence, Multiple Applications",
               "EKATVA — an AI-powered Personal Digital Agent with a one-command interface", CHAMPAGNE)

# Left: Description card
card_premium(s, 0.55, 1.75, 6.3, 4.9, fill=CARD, line=BORDER, radius=0.12, glow=True, glow_color=CHAMPAGNE)
tx(s, 0.95, 2.0, 5.5, 1.2,
   [dict(text="EKATVA is a proposed AI-powered Personal Digital Agent that provides ONE command interface to manage tasks across connected applications.",
         size=14, color=WHITE, line=1.2, font=FONT_UI)],
   anchor=MSO_ANCHOR.TOP)

bullet_rich(s, 0.95, 3.4, 5.5, 3.0, [
    "One Interface: Unified command centre",
    "Natural Language: Speak or type normally",
    "Internet Intelligence: Web search & cited sources",
    "Connected Apps: Gmail, Calendar, Notion & more",
    "Deep Research: Autonomous multi-source verification",
    "Coordinated Execution: Multi-step task planning",
    "One Result: Organised, summarised, scheduled"
], size=13, gap=8, marker="✦  ", marker_color=CHAMPAGNE)

# Chatbot vs Agent strip inside the left card
tx(s, 0.95, 5.86, 5.5, 0.24,
   [dict(text="THE  DIFFERENCE", size=8, color=MUTED, bold=True, font=FONT_UI)])
chip_premium(s, 0.95, 6.12, 2.3, 0.44, "Chatbot", size=10, color=MUTED,
             fill=CARD, line=BORDER, radius=0.2, bold=True,
             sub="answers questions", sub_size=7.5, sub_color=MUTED2)
arrow_right_premium(s, 3.34, 6.24, 0.28, 0.2, fill=CHAMPAGNE)
chip_premium(s, 3.72, 6.12, 2.75, 0.44, "EKATVA Agent", size=10, color=COPPER,
             fill=CARD_HI, line=COPPER, radius=0.2, bold=True,
             sub="completes tasks", sub_size=7.5, sub_color=SOFT)

# Right: Flow visual
rx = 7.2
# Step 1: Command
chip_premium(s, rx, 1.75, 5.6, 0.58, "ONE NATURAL-LANGUAGE COMMAND", size=12,
             color=WHITE, fill=CHAMPAGNE_DARK, line=CHAMPAGNE, radius=0.1, bold=True)

# Arrow down
arrow_down_premium(s, rx + 2.6, 2.45, 0.3, 0.25, fill=CHAMPAGNE)

# Step 2: EKATVA Core
circle_premium(s, rx + 2.75, 3.7, 1.8, "EKATVA", size=15, fill=CARD_HI, line=COPPER, color=WHITE, glow=True)

# Connected apps
apps3 = [("Gmail", COPPER), ("Calendar", CHAMPAGNE), ("Notion", EMERALD)]
for i, (name, col) in enumerate(apps3):
    y = 3.1 + i * 0.85
    conn(s, rx + 3.6, 3.7, rx + 4.3, y + 0.25, color=col, w=1.5)
    chip_premium(s, rx + 4.3, y, 1.1, 0.52, name, size=10, fill=CARD, line=col, radius=0.15, icon="◉")

# Arrow down
arrow_down_premium(s, rx + 2.6, 4.9, 0.3, 0.25, fill=COPPER)

# Step 3: Result
chip_premium(s, rx, 5.45, 5.6, 1.15, "ONE  FINAL  RESULT", size=14, color=WHITE,
             fill=CARD, line=COPPER, radius=0.1, bold=True,
             sub="The task is done — organised, summarised, or scheduled", sub_size=10.5, sub_color=SOFT)

footer_premium(s, 3)
notes(s, N3)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — HOW EKATVA WORKS (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_with_mesh(s)
fade_transition(s)
header_premium(s, "SLIDE 04  —  HOW EKATVA WORKS", "From One Command to Completed Tasks",
               "Nine steps from the user's words to verified results", COPPER)

steps = [
    "User opens EKATVA",
    "Gives a text or voice command",
    "AI understands the intention",
    "Request divided into smaller tasks",
    "Agent selects tools, apps & web sources",
    "Permissions checked, actions prepared",
    "User approves sensitive actions",
    "Agent executes supported tasks",
    "EKATVA verifies, cites sources & reports",
]
step_colors = [COPPER, COPPER_LIGHT, CHAMPAGNE, CHAMPAGNE_SOFT, EMERALD, COPPER, CORAL, COPPER, CHAMPAGNE]

gx, gy, cw, chh, gp = 0.55, 1.72, 2.06, 0.82, 0.16
for i, (st, col) in enumerate(zip(steps, step_colors)):
    r_, c_ = divmod(i, 3)
    x = gx + c_ * (cw + gp)
    y = gy + r_ * (chh + gp)
    # Card with step number badge
    sc = card_premium(s, x, y, cw, chh, fill=CARD, line=col, radius=0.12, line_w=1.5)
    # Number badge
    circle_premium(s, x + 0.32, y + chh/2, 0.38, str(i+1), size=10,
                   fill=col, line=None, color=CHARCOAL, bold=True)
    # Step text
    tx(s, x + 0.6, y + 0.06, cw - 0.7, chh - 0.12,
       [dict(text=st, size=10.5, color=SOFT, line=1.08, font=FONT_UI)],
       anchor=MSO_ANCHOR.MIDDLE)

# Right: Example card
card_premium(s, 7.2, 1.72, 5.58, 4.82, fill=CARD_HI, line=COPPER, radius=0.08, glow=True, glow_color=COPPER)
tx(s, 7.45, 1.9, 5.1, 0.35,
   [dict(text="REAL-WORLD EXAMPLE", size=10.5, color=COPPER, bold=True, font=FONT_UI)])
tx(s, 7.45, 2.28, 5.1, 1.0,
   [dict(text="\"Check my important emails, identify pending tasks, add them to Notion and organise my calendar for tomorrow.\"",
          size=12.5, color=WHITE, italic=True, line=1.15, font=FONT_DISPLAY)],
   anchor=MSO_ANCHOR.TOP)

mini = [
    ("AI understands the request", CHAMPAGNE_DARK),
    ("Tasks planned step by step", CHAMPAGNE_DARK),
    ("You preview and approve", COPPER),
    ("Agent executes and reports", COPPER),
]
my = 3.5
for label, colr in mini:
    chip_premium(s, 7.45, my, 4.5, 0.48, label, size=11, color=WHITE, fill=CARD,
                 line=colr, align=PP_ALIGN.LEFT, radius=0.4, icon="▸")
    if my < 4.7:
        arrow_down_premium(s, 9.55, my + 0.48, 0.2, 0.15, fill=MUTED2)
    my += 0.68

tx(s, 7.45, 6.25, 5.1, 0.3,
   [dict(text="Works identically with text or voice input.", size=10, color=MUTED, italic=True, font=FONT_UI)],
   anchor=MSO_ANCHOR.MIDDLE)

# Approval-first callout (fills the lower-left area)
card_premium(s, 0.55, 4.86, 6.45, 1.62, fill=CARD, line=BORDER_HI, radius=0.1)
tx(s, 0.8, 4.98, 6.0, 0.3,
   [dict(text="APPROVAL-FIRST BY DESIGN", size=9, color=COPPER, bold=True, font=FONT_UI)])
approval = [
    ("Nothing irreversible happens without your OK", COPPER),
    ("Full execution history — every action visible", COPPER),
    ("Every answer carries clickable source citations", EMERALD),
]
for k, (txt_, col) in enumerate(approval):
    yk = 5.32 + k * 0.36
    circle_premium(s, 0.94, yk + 0.13, 0.14, None, fill=col, line=None)
    tx(s, 1.12, yk, 5.7, 0.3,
       [dict(text=txt_, size=10.5, color=SOFT, font=FONT_UI)],
       anchor=MSO_ANCHOR.MIDDLE)

footer_premium(s, 4)
notes(s, N4)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — CAPABILITIES (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_with_mesh(s)
fade_transition(s)
header_premium(s, "SLIDE 05  —  CAPABILITIES", "What Can EKATVA Do?",
               "Everyday capabilities grouped into four categories (proposed, subject to integrations and permissions)", CHAMPAGNE)

cats = [
    ("PERSONAL LIFE", COPPER, ["Organise schedules", "Set reminders", "Manage daily plans", "Monitor pages & track changes"]),
    ("COMMUNICATION", CHAMPAGNE, ["Summarise important emails", "Prepare email replies", "Identify urgent messages", "Summarise web pages with citations"]),
    ("STUDENT LIFE", EMERALD, ["Track assignments", "Organise study schedules", "Create task lists", "Manage deadlines"]),
    ("PROFESSIONAL WORK", COPPER, ["Organise meetings", "Coordinate tasks", "Prepare daily summaries", "Automate repetitive workflows"]),
]
dims = [(0.55, 1.82), (6.85, 1.82), (0.55, 4.27), (6.85, 4.27)]
initials = ["P", "C", "S", "W"]
for (x, y), (nm, ac, its), ini in zip(dims, cats, initials):
    card_premium(s, x, y, 5.95, 2.28, fill=CARD, line=ac, radius=0.1, line_w=1.5, glow=True, glow_color=ac)
    # Icon circle with category initial
    circle_premium(s, x + 0.5, y + 0.5, 0.5, ini, size=16, fill=ac, line=None,
                   color=CHARCOAL, bold=True, glow=True)
    # Category name
    tx(s, x + 0.95, y + 0.2, 4.6, 0.5,
       [dict(text=nm, size=15, color=WHITE, bold=True, font=FONT_DISPLAY, align=PP_ALIGN.LEFT)],
       anchor=MSO_ANCHOR.MIDDLE)
    # Items
    bullet_rich(s, x + 0.5, y + 0.88, 5.1, 1.35, its, size=11, gap=5, marker="▸  ", marker_color=ac)

# Disclaimer
tx(s, 0.55, 6.6, 12.2, 0.4,
   [dict(text="Note: All capabilities are PROPOSED — they depend on supported integrations and the permissions each user grants.",
          size=11, color=COPPER, italic=True, font=FONT_UI)],
   anchor=MSO_ANCHOR.MIDDLE)

footer_premium(s, 5)
notes(s, N5)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 6 — TECHNOLOGY STACK (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_with_mesh(s)
fade_transition(s)
header_premium(s, "SLIDE 06  —  TECHNOLOGY", "Proposed Technology Stack",
               "One stack, explained simply — the platform EKATVA would be built on", EMERALD)

bands = [
    ("USER APPS", COPPER, [
        ("React Native + Expo", "Mobile application"),
        ("Next.js + React", "Web application"),
        ("", "")
    ]),
    ("BACKEND", CHAMPAGNE, [
        ("Node.js + TypeScript + Fastify", "Manages backend operations & core logic"),
        ("", ""),
        ("", "")
    ]),
    ("AI LAYER", EMERALD, [
        ("OpenAI / Claude API", "Understand user instructions"),
        ("LangGraph", "Coordinate multi-step agent workflows"),
        ("", "")
    ]),
    ("DATA", COPPER, [
        ("PostgreSQL + Prisma + pgvector", "Store user & task data, agent memory"),
        ("", ""),
        ("", "")
    ]),
    ("INTEGRATIONS", CHAMPAGNE_SOFT, [
        ("OAuth 2.0", "Secure authorised sign-in"),
        ("REST APIs", "Standard app connections"),
        ("MCP", "Common protocol for tool access")
    ]),
    ("WEB & SEARCH", COPPER_LIGHT, [
        ("Tavily / Serper APIs", "Multi-provider intelligent web search"),
        ("Playwright", "Autonomous browser automation & extraction"),
        ("BullMQ Jobs", "Scheduled & recurring background tasks")
    ]),
    ("INFRASTRUCTURE", EMERALD, [
        ("Redis + BullMQ", "Background task queue"),
        ("Docker + AWS / Railway / Vercel", "Deployment"),
        ("", "")
    ]),
]

by, bh, bgp = 1.8, 0.60, 0.075
for i, (nm, ac, comps) in enumerate(bands):
    y = by + i * (bh + bgp)
    # Category label
    chip_premium(s, 0.55, y, 2.0, bh, nm, size=9.5, color=ac, bold=True,
                 fill=CARD_HI, line=ac, radius=0.15, align=PP_ALIGN.CENTER)
    # Components
    valid_comps = [(t, d) for t, d in comps if t]
    ncols = len(valid_comps)
    if ncols == 0:
        continue
    total_w = 9.7
    gap_c = 0.15
    w_ = (total_w - (ncols - 1) * gap_c) / ncols
    for j, (t_, d_) in enumerate(valid_comps):
        chip_premium(s, 2.72 + j * (w_ + gap_c), y + 0.02, w_, bh - 0.04, t_,
                     size=11.5, fill=CARD, line=BORDER, radius=0.08,
                     sub=d_, sub_size=8.5, sub_color=MUTED, align=PP_ALIGN.CENTER)

# Flow description
tx(s, 0.55, 6.55, 12.2, 0.4,
   [dict(text="Data flows:  your command  →  backend  →  AI plan  →  web + authorised app actions  →  your cited result.",
          size=10.5, color=MUTED, italic=True, font=FONT_UI)],
   anchor=MSO_ANCHOR.MIDDLE)

footer_premium(s, 6)
notes(s, N6)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 7 — MARKET RESEARCH (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_with_mesh(s)
fade_transition(s)
header_premium(s, "SLIDE 07  —  MARKET RESEARCH", "Existing Solutions & Our Opportunity",
               "Honest view of real products in the market today", CHAMPAGNE)

comps = [
    ("Zapier", COPPER, "Connects thousands of apps, reliable workflow automation",
     "Gap: users must manually build & maintain trigger-action workflows"),
    ("n8n", CHAMPAGNE, "Flexible, open-source automation with AI-friendly nodes",
     "Gap: technical setup and node wiring — built for developers"),
    ("ChatGPT", EMERALD, "Connected apps and supported in-chat actions",
     "Gap: general chat product — no unified daily briefings, monitoring or approvals"),
    ("Lindy", COPPER, "AI assistants that automate business workflows",
     "Gap: geared to business processes, not an everyday personal command centre"),
    ("Power Automate", CHAMPAGNE_SOFT, "Enterprise-grade business process automation",
     "Gap: office/IT oriented with complex setup — not for personal use"),
]

cy0 = 1.8
for i, (nm, ac, ds, gap) in enumerate(comps):
    y = cy0 + i * 0.96
    card_premium(s, 0.55, y, 6.5, 0.88, fill=CARD, line=BORDER, radius=0.14)
    chip_premium(s, 0.75, y + 0.08, 1.6, 0.40, nm, size=10.5, fill=CARD_HI, line=ac, radius=0.3, bold=True)
    tx(s, 2.5, y + 0.08, 4.4, 0.42,
       [dict(text=ds, size=9.5, color=SOFT, line=1.02, font=FONT_UI)],
       anchor=MSO_ANCHOR.MIDDLE)
    tx(s, 0.78, y + 0.52, 6.0, 0.3,
       [dict(text=gap, size=9, color=CORAL, italic=True, line=1.0, font=FONT_UI)],
       anchor=MSO_ANCHOR.TOP)

# Right: Why EKATVA is Different
card_premium(s, 7.2, 1.8, 5.58, 4.9, fill=CARD_HI, line=COPPER, radius=0.08, glow=True, glow_color=COPPER)
tx(s, 7.45, 1.94, 5.1, 0.32,
   [dict(text="WHY EKATVA IS DIFFERENT", size=10.5, color=COPPER, bold=True, font=FONT_UI)])
tx(s, 7.45, 2.28, 5.1, 0.55,
   [dict(text="Each tool above is strong at one layer. EKATVA is designed to combine every layer in one personal product:",
          size=10, color=SOFT, italic=True, line=1.1, font=FONT_UI)],
   anchor=MSO_ANCHOR.TOP)

bullet_rich(s, 7.45, 2.94, 5.1, 1.85, [
    "Chatbot simplicity + agent actions + automation, together",
    "Zero workflow building — commands in plain language",
    "Personal memory, daily briefings & proactive reminders",
    "Transparent history with per-action approvals",
    "Learns from web docs; monitors pages & GitHub repos",
    "Freemium from ₹0, built for students & professionals",
], size=10, gap=6, marker="✦  ", marker_color=COPPER)

# Layer coverage strip
tx(s, 7.45, 4.82, 5.1, 0.26,
   [dict(text="ONE PRODUCT, EVERY LAYER", size=8, color=MUTED, bold=True, font=FONT_UI)])
layers = ["Chat", "Actions", "Automate", "Memory", "Briefings", "Approvals"]
lx = 7.45
for lname in layers:
    chip_premium(s, lx, 5.1, 0.8, 0.3, lname, size=7.5, color=SOFT,
                 fill=CARD, line=BORDER_HI, radius=0.4, bold=True)
    lx += 0.85

# Validation note
tx(s, 7.45, 5.56, 5.1, 0.5,
   [dict(text="Fast-growing Deep Research category — Perplexity, ChatGPT and Gemini validate the demand for autonomous, cited research assistants.",
          size=8.5, color=MUTED, italic=True, line=1.1, font=FONT_UI)],
   anchor=MSO_ANCHOR.TOP)

# Unique badge
chip_premium(s, 7.45, 6.14, 5.1, 0.42,
             "Unique: no single tool combines ALL of these in one everyday command centre.",
             size=9, color=COPPER, bold=True, italic=True,
             fill=None, line=COPPER, radius=0.25, align=PP_ALIGN.CENTER)

# Fairness note
tx(s, 0.55, 6.62, 6.5, 0.36,
   [dict(text="Typical positioning in each category — existing products are powerful, and exact features vary and evolve fast.",
          size=9, color=MUTED2, italic=True, line=1.05, font=FONT_UI)],
   anchor=MSO_ANCHOR.MIDDLE)

footer_premium(s, 7)
notes(s, N7)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 8 — DIFFERENTIATION (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_with_mesh(s)
fade_transition(s)
header_premium(s, "SLIDE 08  —  WHY EKATVA?", "Our Differentiation",
               "What we would build EKATVA around — presented fairly", COPPER)

# Left: Pillars
pil = [
    "One command centre for everyday digital life",
    "Natural language instead of building workflows",
    "Coordination of tasks across connected apps",
    "Autonomous web browsing & Deep Research",
    "Internet intelligence with cited, ranked sources",
    "Learns from web docs with source & timestamp memory",
    "Personal context with full user controls",
    "Proactive reminders, daily briefings & monitoring",
    "Transparent execution history",
    "User approval before sensitive actions",
]
for i, p_ in enumerate(pil):
    tx(s, 0.55, 1.9 + i * 0.42, 4.65, 0.40,
       [dict(text="✦  " + p_, size=10.5, color=SOFT, font=FONT_UI)],
       anchor=MSO_ANCHOR.MIDDLE)

# Right: Comparison table
cc = card_premium(s, 5.35, 1.78, 7.43, 4.4, fill=CARD, line=BORDER, radius=0.1)

# Column headers
cols = [("Simple Chatbot", MUTED), ("Automation Tool", MUTED), ("EKATVA (proposed)", COPPER)]
colx = [8.2, 9.7, 11.2]
colw = 1.4

for x, (cnm, cc_) in zip(colx, cols):
    chip_premium(s, x, 1.96, colw, 0.5, cnm, size=9, color=cc_,
                 fill=CARD_HI, line=cc_ if cc_ == COPPER else BORDER, radius=0.4, align=PP_ALIGN.CENTER)

# Table rows
rowsc = [
    ("Understands natural language", "Yes", "Limited", "Yes"),
    ("Connects to your apps", "No", "Yes", "Planned"),
    ("Takes authorised actions", "No", "Yes", "Planned"),
    ("Shows execution history", "No", "Limited", "Planned"),
    ("Personal proactive assistant", "No", "No", "Planned"),
]
ry0 = 2.62
for i, (lbl, a, b, c_) in enumerate(rowsc):
    y = ry0 + i * 0.58
    if i > 0:
        conn(s, 5.75, y, 12.5, y, color=RGBColor(0x1E, 0x2A, 0x56), w=0.6)
    tx(s, 5.55, y, 2.55, 0.54,
       [dict(text=lbl, size=10, color=SOFT, line=1.0, font=FONT_UI)],
       anchor=MSO_ANCHOR.MIDDLE)
    for x, v in zip(colx, (a, b, c_)):
        good = v in ("Yes", "Planned")
        lim = v == "Limited"
        colr = COPPER if v == "Planned" else (WHITE if good else MUTED)
        sym = "✓ " if good else "– "
        tx(s, x - 0.05, y, colw, 0.54,
           [dict(text=sym + v, size=10, color=colr, bold=(not lim), italic=lim, font=FONT_UI, align=PP_ALIGN.CENTER)],
           align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

tx(s, 5.35, 5.66, 7.43, 0.44,
   [dict(text="Typical products grouped by category — exact features vary by product. EKATVA entries are our proposed design.",
          size=8.5, color=MUTED2, italic=True, line=1.05, font=FONT_UI)],
   anchor=MSO_ANCHOR.MIDDLE)

# Quote card
qb = card_premium(s, 0.55, 6.32, 12.23, 0.58, fill=CHAMPAGNE_DARK, line=CHAMPAGNE, radius=0.25, line_w=1.5)
tx(s, 0.8, 6.32, 11.7, 0.58,
   [dict(text="\"EKATVA is not just about connecting apps. It is about making your digital life easier to manage.\"",
          size=13, color=WHITE, bold=True, italic=True, font=FONT_DISPLAY, align=PP_ALIGN.CENTER)],
   anchor=MSO_ANCHOR.MIDDLE)

footer_premium(s, 8)
notes(s, N8)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 9 — TARGET CUSTOMERS (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_with_mesh(s)
fade_transition(s)
header_premium(s, "SLIDE 09  —  TARGET CUSTOMERS", "Who Would Use EKATVA?",
               "Five initial customer segments — two primary", CHAMPAGNE)

seg = [
    ("College Students", COPPER, "Assignments, deadlines & schedules — all in one place", True),
    ("Working Professionals", CHAMPAGNE, "Daily coordination without constant app-hopping", True),
    ("Freelancers", EMERALD, "Match client communication & schedules in one flow", False),
    ("Entrepreneurs", COPPER, "One view across scattered business communication", False),
    ("Small Business Owners", CHAMPAGNE_SOFT, "Simple automation without technical staff", False),
]

xw, gap = 2.32, 0.16
x0 = 0.55
seg_initials = ["S", "P", "F", "E", "B"]
for i, (nm, ac, ds, prim) in enumerate(seg):
    x = x0 + i * (xw + gap)
    fillc = CARD_HI if prim else CARD
    lc = ac if prim else BORDER
    card_premium(s, x, 1.82, xw, 2.9, fill=fillc, line=lc, radius=0.1, line_w=1.5 if prim else 1.0, glow=prim, glow_color=ac)
    circle_premium(s, x + xw/2, 2.37, 0.6, seg_initials[i], size=17, fill=ac, line=None,
                   color=CHARCOAL, bold=True, glow=True)
    tx(s, x + 0.12, 2.74, xw - 0.24, 0.7,
       [dict(text=nm, size=12.5, color=WHITE, bold=True, font=FONT_DISPLAY, align=PP_ALIGN.CENTER, line=1.02)])
    tx(s, x + 0.15, 3.46, xw - 0.3, 1.0,
       [dict(text=ds, size=10, color=SOFT, align=PP_ALIGN.CENTER, line=1.1, font=FONT_UI)])
    if prim:
        chip_premium(s, x + 0.26, 4.26, xw - 0.52, 0.3, "PRIMARY", size=8.5,
                     color=CHARCOAL, fill=ac, line=None, radius=0.4, bold=True)

# Primary target callout
card_premium(s, 0.55, 5.0, 12.23, 1.55, fill=CARD_HI, line=COPPER, radius=0.1, line_w=1.5, glow=True, glow_color=COPPER)
tx(s, 0.85, 5.15, 11.5, 1.3,
   [dict(text="PRIMARY INITIAL TARGET MARKET", size=10.5, color=COPPER, bold=True, font=FONT_UI, space_after=4),
    dict(text="Students and working professionals who regularly use multiple digital applications.",
         size=15, color=WHITE, bold=True, font=FONT_DISPLAY, space_after=4),
    dict(text="Both segments feel the fragmentation problem daily, adopt new tools quickly, and are reached efficiently through campuses and professional networks.",
         size=10.5, color=SOFT, font=FONT_UI)])

footer_premium(s, 9)
notes(s, N9)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 10 — MVP (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_with_mesh(s)
fade_transition(s)
header_premium(s, "SLIDE 10  —  MVP", "Minimum Viable Product — Proposed Build Plan",
               "The first realistic version we would build (proposed — no features are completed yet)", COPPER)

mvp = [
    "User registration & login",
    "Connect Gmail",
    "Connect Google Calendar",
    "Connect Notion",
    "Natural-language command interface",
    "AI understanding of instructions",
    "Multi-step task planning",
    "Email summarisation",
    "Email reply preparation",
    "Calendar event creation",
    "Notion task creation",
    "Deep Research mode (search, verify, report)",
    "Web citations in answers",
    "Execution history",
    "Approval before sensitive actions",
]
gx0, gy0, cw2, chh2 = 0.55, 1.78, 2.94, 0.46
for i, m in enumerate(mvp):
    r_, c_ = divmod(i, 2)
    x = gx0 + c_ * (cw2 + 0.16)
    y = gy0 + r_ * (chh2 + 0.095)
    chip_premium(s, x, y, cw2, chh2, m, size=10, color=WHITE, fill=CARD,
                 line=BORDER, align=PP_ALIGN.LEFT, radius=0.25, icon="✓")

tx(s, 0.55, 6.4, 6.3, 0.5,
   [dict(text="15 proposed features — nothing shown is completed development.",
          size=10, color=COPPER, italic=True, font=FONT_UI)],
   anchor=MSO_ANCHOR.MIDDLE)

# Demo scenario card
card_premium(s, 6.85, 1.78, 5.93, 4.86, fill=CARD_HI, line=COPPER, radius=0.08, glow=True, glow_color=COPPER)
tx(s, 7.1, 1.94, 5.4, 0.35,
   [dict(text="DEMONSTRATION SCENARIO", size=10.5, color=COPPER, bold=True, font=FONT_UI)])
tx(s, 7.1, 2.28, 5.4, 0.8,
   [dict(text="\"Check my emails, find important tasks, add them to Notion and organise my calendar for tomorrow.\"",
          size=12.5, color=WHITE, italic=True, line=1.1, font=FONT_DISPLAY)],
   anchor=MSO_ANCHOR.TOP)

seq = [
    "Read authorised emails",
    "Identify important tasks",
    "Prepare a task list",
    "Ask for approval",
    "Create approved Notion tasks",
    "Review available calendar slots",
    "Suggest / create approved schedule",
    "Display final summary",
]
sy = 3.1
for i, stp in enumerate(seq):
    is_key = i in (3, 7)
    chip_premium(s, 7.1, sy, 5.42, 0.38, f"{i+1}.  {stp}", size=9.5, color=WHITE,
                 fill=CARD, line=COPPER if is_key else BORDER, align=PP_ALIGN.LEFT, radius=0.4,
                 icon="▸" if is_key else "•")
    sy += 0.43

footer_premium(s, 10)
notes(s, N10)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 11 — BUSINESS MODEL (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_with_mesh(s)
fade_transition(s)
header_premium(s, "SLIDE 11  —  BUSINESS MODEL", "How Will EKATVA Earn Money?",
               "Proposed freemium subscription model — illustrative pricing, to be validated", CHAMPAGNE)

plans = [
    ("FREE", COPPER, "₹0", "Start free, forever",
     ["Limited monthly AI tasks", "2–3 connected apps", "Basic automation"], False),
    ("PRO", CHAMPAGNE, "₹299 /month", "For daily power users",
     ["More connected applications", "Higher task limits",
      "Personal preferences & memory", "Recurring workflows"], True),
    ("PREMIUM", EMERALD, "₹699 /month", "For maximum automation",
     ["Higher usage limits", "Advanced multi-step workflows",
      "Proactive assistance", "Priority execution"], False),
    ("BUSINESS / TEAM", COPPER, "Custom", "For teams & businesses",
     ["Team workflows", "Shared automation",
      "Administrative controls"], False),
]

px0, pw, pgap = 0.55, 2.98, 0.12
for i, (nm, ac, pr, tag, its, hi) in enumerate(plans):
    x = px0 + i * (pw + pgap)
    fill = CARD_HI if hi else CARD
    line = ac if hi else BORDER
    lw = 2.0 if hi else 1.0
    glow = hi
    card_premium(s, x, 1.8, pw, 4.42, fill=fill, line=line, line_w=lw, radius=0.1, glow=glow, glow_color=ac)
    if hi:
        chip_premium(s, x + pw - 1.12, 1.94, 0.94, 0.26, "FLAGSHIP", size=7.5,
                     color=CHARCOAL, fill=ac, line=None, radius=0.5, bold=True, align=PP_ALIGN.CENTER)
    tx(s, x + 0.15, 1.98, pw - 0.3, 0.32,
       [dict(text=nm, size=12, color=ac if hi else SOFT, bold=True, font=FONT_DISPLAY, align=PP_ALIGN.CENTER)])
    tx(s, x + 0.15, 2.3, pw - 0.3, 0.48,
       [dict(text=pr, size=18, color=WHITE, bold=True, font=FONT_DISPLAY, align=PP_ALIGN.CENTER)])
    tx(s, x + 0.15, 2.78, pw - 0.3, 0.28,
       [dict(text=tag, size=9, color=MUTED, italic=True, font=FONT_UI, align=PP_ALIGN.CENTER)])
    # Divider
    divider(s, x + 0.45, 3.12, pw - 0.9, color=ac if hi else BORDER, thickness=1)
    bullet_rich(s, x + 0.28, 3.28, pw - 0.5, 2.8, its, size=10.5, gap=8, marker="▸  ", marker_color=ac)

tx(s, 0.55, 6.4, 12.2, 0.55,
   [dict(text="Pricing note: Prices above are PROPOSED ASSUMPTIONS for the business plan — not established market prices. They would be validated through customer research and actual AI infrastructure costs.",
          size=10.5, color=COPPER, italic=True, line=1.1, font=FONT_UI)],
   anchor=MSO_ANCHOR.MIDDLE)

footer_premium(s, 11)
notes(s, N11)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 12 — MARKETING (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_with_mesh(s)
fade_transition(s)
header_premium(s, "SLIDE 12  —  MARKETING", "How We Would Attract Users",
               "Three phases — campus to professionals to small businesses", EMERALD)

phases = [
    ("PHASE 1 — CAMPUS LAUNCH", COPPER, ["College campus promotion", "Student ambassadors",
                                          "Live demonstrations", "Instagram & LinkedIn",
                                          "Referral programme"]),
    ("PHASE 2 — PROFESSIONALS", CHAMPAGNE, ["Freelancers & professionals", "Productivity communities",
                                           "Short demonstration videos",
                                           "User testimonials (once available)"]),
    ("PHASE 3 — SMALL BUSINESS", EMERALD, ["Team subscriptions",
                                           "Partnerships with relevant service providers"]),
]

phase_keys = ["Live demos are the wow moment", "Testimonials once we have users", "Partnership-led growth"]
px0, pw2, pgap2 = 0.55, 3.9, 0.24
for i, (nm, ac, its) in enumerate(phases):
    x = px0 + i * (pw2 + pgap2)
    card_premium(s, x, 1.8, pw2, 3.3, fill=CARD, line=ac if i == 0 else BORDER,
                 radius=0.1, line_w=1.5 if i == 0 else 1.0, glow=(i==0), glow_color=ac)
    tx(s, x + 0.2, 1.92, pw2 - 0.4, 0.5,
       [dict(text=nm, size=11.5, color=ac, bold=True, font=FONT_DISPLAY, line=1.05)])
    bullet_rich(s, x + 0.2, 2.48, pw2 - 0.4, 2.1, its, size=10.5, gap=6, marker="▸  ", marker_color=ac)
    # Key tactic line
    divider(s, x + 0.2, 4.42, pw2 - 0.4, color=BORDER, thickness=1)
    tx(s, x + 0.2, 4.52, pw2 - 0.4, 0.4,
       [dict(text="KEY: " + phase_keys[i], size=8.5, color=MUTED, italic=True, font=FONT_UI)])
    if i < 2:
        arrow_right_premium(s, x + pw2 + 0.015, 3.2, 0.21, 0.3, fill=ac, glow=True)

# Customer Journey
tx(s, 0.55, 5.28, 6.0, 0.32,
   [dict(text="THE CUSTOMER JOURNEY", size=10, color=COPPER, bold=True, font=FONT_UI)])

journey = ["Awareness", "Free Signup", "First Automation", "Regular Usage", "Paid Subscription"]
jx = 0.55
widths = [1.55, 1.75, 3.05, 2.1, 2.7]
for i, (w_, jn) in enumerate(zip(widths, journey)):
    hi = (i == 2)
    chip_premium(s, jx, 5.7, w_, 0.6, jn, size=11,
                 color=CHARCOAL if hi else WHITE, fill=COPPER if hi else CARD,
                 line=None if hi else BORDER, radius=0.35, bold=True)
    if i < 4:
        arrow_right_premium(s, jx + w_ + 0.03, 5.9, 0.28, 0.26, fill=CHAMPAGNE)
    jx += w_ + 0.34

tx(s, 0.55, 6.55, 12.0, 0.35,
   [dict(text="The magic moment: the first time a user's command actually completes across their apps.",
          size=10.5, color=MUTED, italic=True, font=FONT_UI)],
   anchor=MSO_ANCHOR.MIDDLE)

footer_premium(s, 12)
notes(s, N12)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 13 — CHALLENGES & SOLUTIONS (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_with_mesh(s)
fade_transition(s)
header_premium(s, "SLIDE 13  —  CHALLENGES", "Challenges & Solutions",
               "Realistic startup risks — and how we would address them", CORAL)

ch = [
    ("Privacy & Security", COPPER, "OAuth authentication, encrypted tokens, limited permissions, audit logs, sandboxed execution"),
    ("AI Mistakes", CHAMPAGNE, "Action verification, clear execution previews, user approvals"),
    ("Application Restrictions", EMERALD, "Start with official APIs and supported integrations only"),
    ("AI Operating Costs", COPPER, "Usage limits, efficient models, subscription plans cover compute"),
    ("User Trust", CHAMPAGNE_SOFT, "Transparent activity history & full control over connected accounts"),
    ("Web Misinformation", COPPER_LIGHT, "Cross-verification across independent sources, citations & confidence scores"),
]

y0, rh = 1.78, 0.68
for i, (c_, ac, sl) in enumerate(ch):
    y = y0 + i * (rh + 0.085)
    # Challenge card
    card_premium(s, 0.55, y, 4.3, rh, fill=CARD, line=ac, radius=0.1, line_w=1.5, glow=True, glow_color=ac)
    tx(s, 0.8, y, 3.95, rh,
       [dict(text=c_, size=11.5, color=ac, bold=True, font=FONT_DISPLAY)],
       anchor=MSO_ANCHOR.MIDDLE)
    # Arrow
    arrow_right_premium(s, 4.98, y + rh/2 - 0.13, 0.5, 0.26, fill=ac, glow=True)
    # Solution card
    card_premium(s, 5.6, y, 7.18, rh, fill=CARD_HI, line=BORDER, radius=0.1)
    tx(s, 5.85, y, 6.75, rh,
       [dict(text=sl, size=11, color=WHITE, line=1.05, font=FONT_UI)],
       anchor=MSO_ANCHOR.MIDDLE)

# Key note
card_premium(s, 0.55, 6.4, 12.23, 0.5, fill=CARD, line=COPPER, radius=0.15, line_w=1.5)
tx(s, 0.8, 6.4, 11.7, 0.5,
   [dict(text="Key point: connecting an email address or phone number does NOT automatically grant access to every application — each service needs its own authorised integration and permissions.",
          size=9.5, color=COPPER, italic=True, font=FONT_UI, align=PP_ALIGN.CENTER, line=1.05)],
   anchor=MSO_ANCHOR.MIDDLE)

footer_premium(s, 13)
notes(s, N13)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 14 — ROADMAP (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_with_mesh(s)
fade_transition(s)
header_premium(s, "SLIDE 14  —  ROADMAP", "The Road Ahead",
               "Five realistic phases — from MVP to a unified AI ecosystem", CHAMPAGNE)

phases5 = [
    ("PHASE 1 — MVP", COPPER, "Gmail, Google Calendar,\nNotion + basic AI agent", False),
    ("PHASE 2 — MORE INTEGRATIONS", CHAMPAGNE, "Expand apps, website &\nGitHub monitoring", False),
    ("PHASE 3 — PERSONAL AI MANAGER", EMERALD, "Context, preferences,\nlearning from web docs", False),
    ("PHASE 4 — ADVANCED AUTOMATION", COPPER, "Deep browser automation\n(Playwright) where approved", False),
    ("PHASE 5 — UNIFIED AI ECOSYSTEM", CHAMPAGNE_SOFT, "Toward a comprehensive\npersonal digital agent", True),
]

# Timeline line
tl = arrow_right_premium(s, 0.55, 3.52, 12.23, 0.4, fill=CHAMPAGNE_DARK)

px0, pw3, pgap3 = 0.55, 2.32, 0.17
for i, (nm, ac, ds, fin) in enumerate(phases5):
    x = px0 + i * (pw3 + pgap3)
    # Timeline node
    circle_premium(s, x + pw3/2, 3.72, 0.38, str(i+1), size=10,
                   fill=CHARCOAL, line=ac, color=WHITE, glow=True)
    # Phase name
    chip_premium(s, x, 1.95, pw3, 1.1, nm.replace("\n", " — "), size=9.5,
                 color=WHITE, fill=CARD_HI if fin else CARD,
                 line=ac if fin else BORDER, radius=0.12, align=PP_ALIGN.CENTER, bold=True)
    # Description card — single text frame, vertically centred
    cd = card_premium(s, x, 4.15, pw3, 1.55, fill=CARD if not fin else CARD_HI,
                      line=ac if fin else BORDER, radius=0.1, glow=fin, glow_color=ac)
    tx(s, x + 0.14, 4.15, pw3 - 0.28, 1.55,
       [dict(text=ln_, size=9.5, color=SOFT, align=PP_ALIGN.CENTER, font=FONT_UI,
             line=1.05, space_after=2) for ln_ in ds.split("\n")],
       align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # Vertical connectors
    conn(s, x + pw3/2, 3.05, x + pw3/2, 3.52, color=ac, w=1.5)
    conn(s, x + pw3/2, 3.92, x + pw3/2, 4.15, color=ac, w=1.5)

tx(s, 0.55, 5.9, 12.2, 0.75,
   [dict(text="Honest note: Phases 4–5 depend on external platforms, permissions and regulations — they are exploratory, not commitments.",
          size=11, color=COPPER, italic=True, font=FONT_UI, align=PP_ALIGN.CENTER)],
   align=PP_ALIGN.CENTER)

footer_premium(s, 14)
notes(s, N14)

# ════════════════════════════════════════════════════════════════════════════════
# SLIDE 15 — CONCLUSION (Premium)
# ════════════════════════════════════════════════════════════════════════════════
s = new_slide()
bg_title_slide(s)
fade_transition(s)

# Quote
tx(s, 1.2, 0.55, 10.93, 1.2,
   [dict(text="\"Today, we manage dozens of applications.\"",
          size=26, color=WHITE, bold=True, italic=True, font=FONT_DISPLAY, align=PP_ALIGN.CENTER, space_after=6),
    dict(text="\"Tomorrow, we should only need one intelligent assistant.\"",
         size=26, color=WHITE, bold=True, italic=True, font=FONT_DISPLAY, align=PP_ALIGN.CENTER)],
   anchor=MSO_ANCHOR.MIDDLE)

# Logo mark
logo_mark_premium(s, SLIDE_W/2, 3.35, scale=0.75)

# Brand
tx(s, 1.2, 4.75, 10.93, 0.6,
   [dict(text="EKATVA AI", size=38, color=WHITE, bold=True, font=FONT_DISPLAY, align=PP_ALIGN.CENTER)])
tx(s, 1.2, 5.35, 10.93, 0.45,
   [dict(text="Many Apps. One Intelligence.", size=17, color=COPPER, italic=True,
          bold=True, font=FONT_DISPLAY, align=PP_ALIGN.CENTER)])
tx(s, 1.2, 5.85, 10.93, 0.5,
   [dict(text="THANK YOU", size=22, color=WHITE, bold=True, font=FONT_DISPLAY, align=PP_ALIGN.CENTER)])

# Final thought card
ft = card_premium(s, 1.95, 6.42, 9.45, 0.66, fill=CHAMPAGNE_DARK, line=CHAMPAGNE, radius=0.25, line_w=1.5)
tx(s, 2.15, 6.42, 9.05, 0.66,
   [dict(text="\"Our goal is not to create another app that people have to manage — "
             "but an intelligent assistant that helps them manage everything else.\"",
          size=10.5, color=WHITE, italic=True, font=FONT_DISPLAY, align=PP_ALIGN.CENTER, line=1.05)],
   anchor=MSO_ANCHOR.MIDDLE)

notes(s, N15)

# ─────────────────────────── SAVE & VERIFY ───────────────────────────
prs.core_properties.title = "EKATVA AI - Entrepreneurship Presentation"
prs.core_properties.author = "Vipul Krishna Pandey & Mohan Sharma"
prs.core_properties.subject = "Many Apps. One Intelligence."
prs.core_properties.category = "Entrepreneurship Pitch Deck"
prs.core_properties.keywords = "AI, Personal Digital Agent, Productivity, Automation, Startup"

out = r"EKATVA_Entrepreneurship_Presentation.pptx"
prs.save(out)

# Quick verification
chk = Presentation(out)
n_slides = len(chk.slides)
n_notes = sum(1 for sl in chk.slides if sl.has_notes_slide and sl.notes_slide.notes_text_frame.text.strip())
print("Saved:", out)
print("Slides:", n_slides)
print("Slides with notes:", n_notes)
words = 0
for sl in chk.slides:
    for sh in sl.shapes:
        if sh.has_text_frame:
            words += len(sh.text_frame.text.split())
print("Total on-slide words:", words)