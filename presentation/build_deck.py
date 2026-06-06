#!/usr/bin/env python3
"""Build "The Butterfly Effect" presentation.

Image-heavy, very-little-text deck. All images live in ./assets.
Run:  python3 build_deck.py   ->  produces  The-Butterfly-Effect.pptx
"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(HERE, "assets")

# 16:9 widescreen
SW = Inches(13.333)
SH = Inches(7.5)

# palette
INK      = RGBColor(0x2A, 0x1B, 0x33)   # deep plum
CREAM    = RGBColor(0xFD, 0xF7, 0xEF)
CORAL    = RGBColor(0xFF, 0x6F, 0x91)
AMBER    = RGBColor(0xFF, 0xC2, 0x3C)
MINT     = RGBColor(0x7E, 0xD9, 0xC8)
LAV      = RGBColor(0xB8, 0xA8, 0xE0)
WHITE    = RGBColor(0xFF, 0xFF, 0xFF)

FONT_H = "Trebuchet MS"
FONT_B = "Trebuchet MS"


def set_alpha(fill_or_line_elem, alpha_pct):
    """Apply transparency (0-100, where 100 = fully opaque) to a solidFill srgbClr."""
    srgb = fill_or_line_elem.find(qn("a:solidFill"))
    if srgb is None:
        return
    clr = srgb.find(qn("a:srgbClr"))
    if clr is None:
        return
    a = clr.makeelement(qn("a:alpha"), {"val": str(int(alpha_pct * 1000))})
    clr.append(a)


def add_cover_image(slide, path, darken=0.0):
    """Add a full-bleed cover image (no distortion via crop). Optional dark overlay."""
    with Image.open(path) as im:
        iw, ih = im.size
    ai = iw / ih
    as_ = SW / SH
    pic = slide.shapes.add_picture(path, 0, 0, width=SW, height=SH)
    if ai > as_:  # image wider -> crop sides
        crop = (1 - as_ / ai) / 2
        pic.crop_left = crop
        pic.crop_right = crop
    else:         # image taller -> crop top/bottom
        crop = (1 - ai / as_) / 2
        pic.crop_top = crop
        pic.crop_bottom = crop
    if darken > 0:
        ov = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, SH)
        ov.line.fill.background()
        ov.fill.solid()
        ov.fill.fore_color.rgb = INK
        set_alpha(ov.fill._xPr, int(darken * 100))
        ov.shadow.inherit = False
    return pic


def rounded(slide, x, y, w, h, color, alpha=100):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    sh.line.fill.background()
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    if alpha < 100:
        set_alpha(sh.fill._xPr, alpha)
    sh.shadow.inherit = False
    # softer corners
    try:
        sh.adjustments[0] = 0.12
    except Exception:
        pass
    return sh


def add_text(box, runs, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, space=4):
    """runs: list of paragraphs; each paragraph is list of (text, size, color, bold, font)."""
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, Pt(6))
    first = True
    for para in runs:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = align
        p.space_after = Pt(space)
        p.space_before = Pt(0)
        for (text, size, color, bold, font) in para:
            r = p.add_run()
            r.text = text
            r.font.size = Pt(size)
            r.font.bold = bold
            r.font.color.rgb = color
            r.font.name = font


# ---------------------------------------------------------------- slide makers
prs = Presentation()
prs.slide_width = SW
prs.slide_height = SH
BLANK = prs.slide_layouts[6]


def blank():
    return prs.slides.add_slide(BLANK)


def caption_slide(img, kicker, line, accent=CORAL, darken=0.0, emoji=""):
    """Image with a bottom caption bar: small kicker + one short line."""
    s = blank()
    add_cover_image(s, os.path.join(ASSETS, img), darken=darken)
    # bottom bar
    barh = Inches(1.7)
    bar = rounded(s, Inches(0.45), SH - barh - Inches(0.4), SW - Inches(0.9), barh, INK, alpha=62)
    # accent tab
    tab = rounded(s, Inches(0.7), SH - barh - Inches(0.15), Inches(0.16), Inches(1.2), accent, alpha=100)
    # text
    tb = s.shapes.add_textbox(Inches(1.05), SH - barh - Inches(0.4), SW - Inches(2.0), barh)
    paras = []
    if kicker:
        paras.append([(kicker.upper(), 13, accent, True, FONT_H)])
    paras.append([(line + ("  " + emoji if emoji else ""), 23, CREAM, True, FONT_B)])
    add_text(tb, paras, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, space=3)
    return s


def title_slide(img, title, subtitle):
    s = blank()
    add_cover_image(s, os.path.join(ASSETS, img), darken=0.18)
    panelw = Inches(10.5)
    panelh = Inches(3.2)
    px = (SW - panelw) / 2
    py = (SH - panelh) / 2 + Inches(0.3)
    rounded(s, px, py, panelw, panelh, INK, alpha=52)
    tb = s.shapes.add_textbox(px, py, panelw, panelh)
    add_text(tb, [
        [("THE", 26, AMBER, True, FONT_H), (" BUTTERFLY ", 26, CORAL, True, FONT_H), ("EFFECT", 26, MINT, True, FONT_H)],
        [(title, 60, WHITE, True, FONT_H)],
        [(subtitle, 22, CREAM, False, FONT_B)],
    ], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, space=8)
    return s


def divider_slide(img, number, title, accent):
    s = blank()
    add_cover_image(s, os.path.join(ASSETS, img), darken=0.28)
    panelw = Inches(8.2)
    panelh = Inches(3.0)
    px = Inches(0.7)
    py = SH - panelh - Inches(0.9)
    rounded(s, px, py, panelw, panelh, INK, alpha=58)
    rounded(s, px + Inches(0.3), py + Inches(0.35), Inches(0.18), panelh - Inches(0.7), accent, alpha=100)
    tb = s.shapes.add_textbox(px + Inches(0.65), py, panelw - Inches(0.9), panelh)
    add_text(tb, [
        [("EXAMPLE %d" % number, 22, accent, True, FONT_H)],
        [(title, 33, WHITE, True, FONT_H)],
    ], align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, space=8)
    return s


def recap_slide(title, steps, accent):
    """Text-only chain recap on a colored panel (no image)."""
    s = blank()
    bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, SH)
    bg.line.fill.background()
    bg.fill.solid()
    bg.fill.fore_color.rgb = INK
    bg.shadow.inherit = False
    tb = s.shapes.add_textbox(Inches(0.9), Inches(0.6), SW - Inches(1.8), Inches(1.2))
    add_text(tb, [[(title, 34, accent, True, FONT_H)]], align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    body = s.shapes.add_textbox(Inches(0.95), Inches(1.9), SW - Inches(1.9), SH - Inches(2.4))
    chain = "   →   ".join(steps)
    add_text(body, [[(chain, 30, CREAM, True, FONT_B)]], align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP)
    return s


# ---------------------------------------------------------------- the deck
# Intro
title_slide("01-title-butterfly.jpg", "Tiny Flaps,\nGiant Consequences", "A lighthearted tour of history's craziest chain reactions")
caption_slide("02-concept-ripple.jpg", "The idea", "A butterfly flaps its wings... and somewhere a storm is born.", accent=MINT)
caption_slide("03-dominoes.jpg", "How it works", "One tiny nudge. A whole row of history topples over.", accent=AMBER)

# Example 1
divider_slide("10-ex1-divider.jpg", 1, "How a World War\naccidentally created Anime", CORAL)
caption_slide("11-ww2.jpg", "1939–1945", "World War II swallows the whole planet.", accent=CORAL, emoji="🌍")
caption_slide("12-aftermath.jpg", "1945", "The war ends. Japan is left shattered.", accent=CORAL)
caption_slide("13-hardship.jpg", "The hard years", "Economy in ruins. Many don't even have enough to eat.", accent=CORAL)
caption_slide("14-artist.jpg", "1952", "One artist starts drawing comics... just to cheer people up.", accent=AMBER)
caption_slide("15-comics-hope.jpg", "A little light", "The comics give a tired nation a reason to smile.", accent=AMBER)
caption_slide("16-recovery.jpg", "Then...", "Japan rebuilds. And absolutely booms.", accent=MINT)
caption_slide("17-anime-boom.jpg", "The spark catches", "Inspired, a whole generation grabs a pen. Manga & anime EXPLODE.", accent=MINT)
caption_slide("18-punchline.jpg", "...and also", "Manga ended up containing, well... everything.", accent=CORAL, emoji="👀")
recap_slide("So, the chain was:", ["World War", "Hardship", "One comic", "Hope", "Recovery", "Anime", "👀"], CORAL)

# Example 2
divider_slide("20-ex2-divider.jpg", 2, "How a murdered dog\nled to 9/11 & ISIS", AMBER)
caption_slide("21-texas-yard.jpg", "1950s, Texas", "A quiet, sunny street. What could go wrong?", accent=MINT)
caption_slide("22-dog-enters.jpg", "Meet the dog", "A dog wanders into Councilman Charles Hazard's yard.", accent=MINT)
caption_slide("23-villain.jpg", "Uh oh", "Hazard feeds it food laced with glass.", accent=CORAL, emoji="😳", darken=0.05)
caption_slide("24-dog-rip.jpg", "RIP", "The dog doesn't make it. We're all sad.", accent=LAV, emoji="🕯️")
caption_slide("25-revenge.jpg", "Enter the hero", "The dog's young owner, Charlie Wilson, vows revenge.", accent=AMBER)
caption_slide("26-campaign.jpg", "Round one", "He rallies the town to vote Hazard out — and wins.", accent=AMBER)
caption_slide("27-young-senator.jpg", "Hooked on winning", "Charlie loves it. He becomes a state senator at just 27.", accent=AMBER)
caption_slide("28-committee.jpg", "Big leagues", "On the Appropriations Committee, he steers funds to fighters in Soviet-occupied Afghanistan.", accent=CORAL)
caption_slide("29-money-route.jpg", "Keep it quiet", "The money is funneled secretly through Pakistan.", accent=CORAL)
caption_slide("30-training.jpg", "Side effect", "Pakistan becomes a training ground for fighters of every kind.", accent=CORAL)
caption_slide("31-engineer.jpg", "One trainee", "Among them: a civil engineer, son of a Saudi billionaire.", accent=LAV)
caption_slide("32-soviets-out.jpg", "It works", "The fighters push the Soviets out of Afghanistan.", accent=MINT)
caption_slide("33-state.jpg", "Aftermath", "A new theocratic state rises from the rubble.", accent=LAV)
caption_slide("34-memorial.jpg", "Then, 2001", "From that network, Al-Qaeda forms — and carries out 9/11.", accent=LAV, emoji="🕯️")
caption_slide("35-split.jpg", "And then worse", "Two members break away to go even further — founding what becomes ISIS.", accent=CORAL)
caption_slide("36-tldr.jpg", "TL;DR", "Charles Hazard: responsible for one dog... and ISIS.", accent=AMBER)

# Close
caption_slide("40-closing.jpg", "Moral of the story", "Be kind to butterflies. And dogs. You never know.", accent=MINT, emoji="🦋")

out = os.path.join(HERE, "The-Butterfly-Effect.pptx")
prs.save(out)
print("Saved:", out, "| slides:", len(prs.slides._sldIdLst))
