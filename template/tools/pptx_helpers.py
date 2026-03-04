#!/usr/bin/env python3
"""
Библиотека хелперов для генерации PPTX.
Поддерживает форматы: A4 portrait/landscape, 16:9, 4:3, произвольные размеры.
Используется Claude для программной генерации презентаций.

Стили автоматически считываются из HTML-эталонов через load_style().

Пример использования:
    from pptx_helpers import *

    # Загрузить стиль из HTML-эталона (цвета, шрифты, скругления)
    S = load_style('template/html/lime.html')

    prs, blank = create_presentation()

    # Обложка
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_top_bar(s, height=Pt(6))
    txt(s, MARGIN, Inches(2), CONTENT_W, Inches(1), "ЗАГОЛОВОК", size=28, color=WHITE, bold=True)

    # Карточка со скруглением из стиля (если стиль содержит border-radius)
    card(s, MARGIN, Inches(1.5), CONTENT_W, Inches(1), left_bar=PRIMARY,
         corner_radius=S['corner_radius'].get('dcard', 0))

    prs.save("output.pptx")
"""

from pathlib import Path as _Path

from pptx import Presentation as _Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from parse_html_style import load_style as _load_style_raw


# ===== ЦВЕТА ПО УМОЛЧАНИЮ (Нейроинформ: тёмная тема) =====
# Переопределяй эти значения при необходимости в своём скрипте
BG = RGBColor(0x00, 0x00, 0x00)
BG_CARD = RGBColor(0x17, 0x17, 0x17)
BG_SURFACE = RGBColor(0x1C, 0x1C, 0x1C)
PRIMARY = RGBColor(0xFE, 0x54, 0x28)
PRIMARY_HOVER = RGBColor(0xFF, 0x7C, 0x59)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
TEXT_SEC = RGBColor(0xA3, 0xA3, 0xA3)
TEXT_MUTED = RGBColor(0x66, 0x66, 0x66)
BORDER = RGBColor(0x49, 0x48, 0x4B)

FONT = 'PT Sans'

# Константа: 1 CSS px = 9525 EMU (при 96 DPI)
_PX_TO_EMU = 9525

# ===== ФОРМАТЫ СЛАЙДОВ =====
FORMATS = {
    'a4-portrait':  (Emu(7560000), Emu(10692000)),   # 210mm × 297mm
    'a4-landscape': (Emu(10692000), Emu(7560000)),    # 297mm × 210mm
    '16:9':         (Inches(13.333), Inches(7.5)),    # Стандартный widescreen
    '4:3':          (Inches(10), Inches(7.5)),        # Классический
}

# Значения по умолчанию (A4 portrait) — обновляются через create_presentation()
SLIDE_W = FORMATS['a4-portrait'][0]
SLIDE_H = FORMATS['a4-portrait'][1]
MARGIN = Inches(0.65)
CONTENT_W = SLIDE_W - MARGIN * 2


def create_presentation(fmt='a4-portrait', width_mm=None, height_mm=None):
    """
    Создать презентацию. Возвращает (prs, blank_layout).

    fmt: 'a4-portrait' | 'a4-landscape' | '16:9' | '4:3'
    width_mm, height_mm: произвольные размеры в мм (игнорируют fmt)
    """
    global SLIDE_W, SLIDE_H, MARGIN, CONTENT_W

    if width_mm and height_mm:
        SLIDE_W = Emu(int(width_mm * 36000))
        SLIDE_H = Emu(int(height_mm * 36000))
    elif fmt in FORMATS:
        SLIDE_W, SLIDE_H = FORMATS[fmt]
    else:
        raise ValueError(f"Неизвестный формат: {fmt}. Доступные: {', '.join(FORMATS.keys())}")

    MARGIN = Inches(0.65)
    CONTENT_W = SLIDE_W - MARGIN * 2

    prs = _Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    blank = prs.slide_layouts[6]
    return prs, blank


def load_style(html_path):
    """
    Загрузить стиль из HTML-эталона. Обёртка над parse_html_style.load_style().

    Возвращает dict:
        colors       — dict: name → RGBColor
        colors_hex   — dict: name → '#rrggbb'
        font         — str (название шрифта)
        corner_radius — dict: class_name → px (int)
    """
    return _load_style_raw(html_path)


def make_shape(slide, left, top, width, height, corner_radius_px=0):
    """
    Создать прямоугольник или скруглённый прямоугольник.
    corner_radius_px: скругление в CSS-пикселях (0 = обычный прямоугольник).
    """
    if corner_radius_px > 0:
        # MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE = 5
        shape = slide.shapes.add_shape(5, left, top, width, height)
        radius_emu = corner_radius_px * _PX_TO_EMU
        min_side = min(int(width), int(height))
        if min_side > 0:
            adj = radius_emu / min_side
            shape.adjustments[0] = min(adj, 0.5)
    else:
        shape = slide.shapes.add_shape(1, left, top, width, height)
    return shape


def set_slide_bg(slide, color=None):
    """Установить фон слайда."""
    if color is None:
        color = BG
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_top_bar(slide, height=None, color=None):
    """Добавить цветную полосу вверху слайда."""
    if height is None:
        height = Pt(4)
    if color is None:
        color = PRIMARY
    bar = slide.shapes.add_shape(1, 0, 0, SLIDE_W, height)
    bar.fill.solid()
    bar.fill.fore_color.rgb = color
    bar.line.fill.background()


def add_footer(slide, text_left, page_num, font_name=None, bg_color=None,
               text_color=None, border_color=None):
    """Добавить нижний колонтитул."""
    if font_name is None:
        font_name = FONT
    if bg_color is None:
        bg_color = BG_CARD
    if text_color is None:
        text_color = TEXT_MUTED
    if border_color is None:
        border_color = BORDER

    fh = Inches(0.38)
    ft = SLIDE_H - fh
    r = slide.shapes.add_shape(1, 0, ft, SLIDE_W, fh)
    r.fill.solid()
    r.fill.fore_color.rgb = bg_color
    r.line.fill.background()
    # border top
    b = slide.shapes.add_shape(1, 0, ft, SLIDE_W, Pt(1))
    b.fill.solid()
    b.fill.fore_color.rgb = border_color
    b.line.fill.background()
    # text
    tb = slide.shapes.add_textbox(MARGIN, ft + Inches(0.06), Inches(5), Inches(0.25))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text_left
    p.font.size = Pt(7)
    p.font.color.rgb = text_color
    p.font.name = font_name
    # page num
    tb2 = slide.shapes.add_textbox(SLIDE_W - MARGIN - Inches(0.4), ft + Inches(0.06), Inches(0.4), Inches(0.25))
    p2 = tb2.text_frame.paragraphs[0]
    p2.text = str(page_num)
    p2.alignment = PP_ALIGN.RIGHT
    p2.font.size = Pt(7)
    p2.font.color.rgb = text_color
    p2.font.name = font_name


def txt(slide, left, top, width, height, text, size=9, color=None,
        bold=False, italic=False, align=PP_ALIGN.LEFT, font_name=None):
    """Однострочный текстовый блок."""
    if color is None:
        color = TEXT_SEC
    if font_name is None:
        font_name = FONT
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.italic = italic
    p.font.name = font_name
    p.alignment = align
    p.space_after = Pt(0)
    p.space_before = Pt(0)
    return tb


def txt_multi(slide, left, top, width, height, lines, size=9, color=None,
              bold=False, line_spacing=None, font_name=None):
    """Многострочный текстовый блок (каждый элемент lines — отдельный параграф)."""
    if color is None:
        color = TEXT_SEC
    if line_spacing is None:
        line_spacing = Pt(14)
    if font_name is None:
        font_name = FONT
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = line
        p.font.size = Pt(size)
        p.font.color.rgb = color
        p.font.bold = bold
        p.font.name = font_name
        p.space_after = Pt(1)
        p.space_before = Pt(1)
    return tb


def card(slide, left, top, width, height, fill=None,
         border=None, left_bar=None, corner_radius=0):
    """
    Карточка с опциональной рамкой, акцентной полосой слева и скруглением.
    corner_radius: скругление углов в CSS-пикселях (0 = прямые углы).
    """
    if fill is None:
        fill = BG_CARD
    r = make_shape(slide, left, top, width, height, corner_radius)
    r.fill.solid()
    r.fill.fore_color.rgb = fill
    if border:
        r.line.color.rgb = border
        r.line.width = Pt(1)
    else:
        r.line.fill.background()
    if left_bar:
        b = slide.shapes.add_shape(1, left, top, Inches(0.05), height)
        b.fill.solid()
        b.fill.fore_color.rgb = left_bar
        b.line.fill.background()
    return r


def highlight(slide, left, top, width, height, color=None, corner_radius=0):
    """
    Акцентный блок (заливка primary-цветом).
    corner_radius: скругление углов в CSS-пикселях (0 = прямые углы).
    """
    if color is None:
        color = PRIMARY
    r = make_shape(slide, left, top, width, height, corner_radius)
    r.fill.solid()
    r.fill.fore_color.rgb = color
    r.line.fill.background()
    return r


def styled_table(slide, left, top, width, data, col_pcts=None,
                 header_color=None, surface_color=None,
                 header_text_color=None, body_text_color=None,
                 font_name=None):
    """
    Стилизованная таблица.
    data: list of rows (list of strings). Row 0 = header.
    col_pcts: list of floats summing to 1.0 for column width ratios.
    Returns (shape, total_height).
    """
    if header_color is None:
        header_color = PRIMARY
    if surface_color is None:
        surface_color = BG_SURFACE
    if header_text_color is None:
        header_text_color = WHITE
    if body_text_color is None:
        body_text_color = TEXT_SEC
    if font_name is None:
        font_name = FONT

    nr = len(data)
    nc = len(data[0])
    rh = Inches(0.28)
    th = rh * nr

    shape = slide.shapes.add_table(nr, nc, left, top, width, th)
    tbl = shape.table

    if col_pcts:
        for i, pct in enumerate(col_pcts):
            tbl.columns[i].width = int(width * pct)

    for r, row in enumerate(data):
        for c, val in enumerate(row):
            cell = tbl.cell(r, c)
            cell.text = val
            is_hdr = r == 0
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(7.5 if is_hdr else 8)
                p.font.color.rgb = header_text_color if is_hdr else body_text_color
                p.font.bold = is_hdr
                p.font.name = font_name
                p.space_after = Pt(0)
                p.space_before = Pt(0)
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.03)
            cell.margin_bottom = Inches(0.03)
            if is_hdr:
                cell.fill.solid()
                cell.fill.fore_color.rgb = header_color
            elif r % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = surface_color
            else:
                cell.fill.background()

    return shape, th


def bold_last_row(shape, data, color=None, bg_color=None):
    """Выделить последнюю строку таблицы (итого)."""
    if color is None:
        color = WHITE
    if bg_color is None:
        bg_color = BG_CARD
    tbl = shape.table
    nr = len(data)
    nc = len(data[0])
    for c in range(nc):
        cell = tbl.cell(nr - 1, c)
        for p in cell.text_frame.paragraphs:
            p.font.bold = True
            p.font.color.rgb = color
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg_color
