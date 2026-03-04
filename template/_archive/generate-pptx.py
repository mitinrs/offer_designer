#!/usr/bin/env python3
"""
Генератор PPTX в формате A4 (вертикальный).
Стиль Marketing_B: чёрный фон, оранжевые акценты, PT Sans.

Использование:
    python3 generate-pptx.py <output.pptx> [logo.png]
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
import os

# ===== ЦВЕТА =====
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

# A4 portrait: 210mm × 297mm
SLIDE_W = Emu(7560000)   # 210mm
SLIDE_H = Emu(10692000)  # 297mm
MARGIN = Inches(0.65)
CONTENT_W = SLIDE_W - MARGIN * 2


def set_slide_bg(slide, color=BG):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_top_bar(slide, height=Pt(4)):
    bar = slide.shapes.add_shape(1, 0, 0, SLIDE_W, height)
    bar.fill.solid()
    bar.fill.fore_color.rgb = PRIMARY
    bar.line.fill.background()


def add_footer(slide, text_left, page_num):
    fh = Inches(0.38)
    ft = SLIDE_H - fh
    r = slide.shapes.add_shape(1, 0, ft, SLIDE_W, fh)
    r.fill.solid()
    r.fill.fore_color.rgb = BG_CARD
    r.line.fill.background()
    # border top
    b = slide.shapes.add_shape(1, 0, ft, SLIDE_W, Pt(1))
    b.fill.solid()
    b.fill.fore_color.rgb = BORDER
    b.line.fill.background()
    # text
    tb = slide.shapes.add_textbox(MARGIN, ft + Inches(0.06), Inches(5), Inches(0.25))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text_left
    p.font.size = Pt(7)
    p.font.color.rgb = TEXT_MUTED
    p.font.name = FONT
    # page num
    tb2 = slide.shapes.add_textbox(SLIDE_W - MARGIN - Inches(0.4), ft + Inches(0.06), Inches(0.4), Inches(0.25))
    p2 = tb2.text_frame.paragraphs[0]
    p2.text = str(page_num)
    p2.alignment = PP_ALIGN.RIGHT
    p2.font.size = Pt(7)
    p2.font.color.rgb = TEXT_MUTED
    p2.font.name = FONT


def txt(slide, left, top, width, height, text, size=9, color=TEXT_SEC,
        bold=False, italic=False, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.italic = italic
    p.font.name = FONT
    p.alignment = align
    p.space_after = Pt(0)
    p.space_before = Pt(0)
    return tb


def txt_multi(slide, left, top, width, height, lines, size=9, color=TEXT_SEC,
              bold=False, line_spacing=Pt(14)):
    """Multiple lines in one textbox via paragraphs."""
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
        p.font.name = FONT
        p.space_after = Pt(1)
        p.space_before = Pt(1)
    return tb


def card(slide, left, top, width, height, fill=BG_CARD,
         border=None, left_bar=None):
    r = slide.shapes.add_shape(1, left, top, width, height)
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


def highlight(slide, left, top, width, height):
    r = slide.shapes.add_shape(1, left, top, width, height)
    r.fill.solid()
    r.fill.fore_color.rgb = PRIMARY
    r.line.fill.background()
    return r


def styled_table(slide, left, top, width, data, col_pcts=None):
    """
    data: list of rows (list of strings). Row 0 = header.
    col_pcts: list of floats summing to 1.0 for column width ratios.
    Returns (shape, total_height).
    """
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
                p.font.color.rgb = WHITE if is_hdr else TEXT_SEC
                p.font.bold = is_hdr
                p.font.name = FONT
                p.space_after = Pt(0)
                p.space_before = Pt(0)
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.03)
            cell.margin_bottom = Inches(0.03)
            if is_hdr:
                cell.fill.solid()
                cell.fill.fore_color.rgb = PRIMARY
            elif r % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = BG_SURFACE
            else:
                cell.fill.background()

    return shape, th


def bold_last_row(shape, data):
    tbl = shape.table
    nr = len(data)
    nc = len(data[0])
    for c in range(nc):
        cell = tbl.cell(nr - 1, c)
        for p in cell.text_frame.paragraphs:
            p.font.bold = True
            p.font.color.rgb = WHITE
        cell.fill.solid()
        cell.fill.fore_color.rgb = BG_CARD


# ==========================================
# ДОКУМЕНТ: Агентская автоматизация бэкофиса
# ==========================================

def build_backoffice_pptx(output_path, logo_path=None):
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    blank = prs.slide_layouts[6]
    FTR = "НЕЙРОИНФОРМ · Внутренний документ · Агентская автоматизация"
    M = MARGIN
    CW = CONTENT_W

    # ==================== SLIDE 1: COVER ====================
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    # thick top bar
    bar = s.shapes.add_shape(1, 0, 0, SLIDE_W, Inches(0.07))
    bar.fill.solid()
    bar.fill.fore_color.rgb = PRIMARY
    bar.line.fill.background()

    y = Inches(0.8)
    if logo_path and os.path.exists(logo_path):
        s.shapes.add_picture(logo_path, M, y, Inches(0.8))
        txt(s, M + Inches(0.9), y + Inches(0.03), Inches(3), Inches(0.4),
            "НЕЙРОИНФОРМ", size=14, color=WHITE, bold=True)
    else:
        txt(s, M, y, Inches(4), Inches(0.4),
            "НЕЙРОИНФОРМ", size=14, color=WHITE, bold=True)
    y += Inches(0.8)

    # badge
    badge = s.shapes.add_shape(1, M, y, Inches(2), Inches(0.28))
    badge.fill.background()
    badge.line.color.rgb = BORDER
    badge.line.width = Pt(1)
    txt(s, M + Inches(0.12), y + Inches(0.03), Inches(1.8), Inches(0.22),
        "ВНУТРЕННИЙ ДОКУМЕНТ", size=6.5, color=TEXT_MUTED)
    y += Inches(0.6)

    # title
    txt(s, M, y, CW, Inches(1.2),
        "Агентская\nавтоматизация\nбэкофиса\nна основе LLM",
        size=28, color=WHITE, bold=True)
    y += Inches(1.6)

    # divider
    d = s.shapes.add_shape(1, M, y, Inches(0.7), Inches(0.04))
    d.fill.solid()
    d.fill.fore_color.rgb = PRIMARY
    d.line.fill.background()
    y += Inches(0.35)

    # areas
    areas = [
        "Управление воронкой продаж и квалификация лидов",
        "Формирование ТКП и коммерческих предложений",
        "Документооборот, согласования и контроль исполнения",
        "Система знаний с языковым интерфейсом",
    ]
    for a in areas:
        # arrow + text as two textboxes
        txt(s, M, y, Inches(0.25), Inches(0.22), "→", size=10, color=PRIMARY, bold=True)
        txt(s, M + Inches(0.25), y, CW - Inches(0.25), Inches(0.22), a, size=9.5, color=TEXT_SEC)
        y += Inches(0.3)
    y += Inches(0.3)

    # info cards (3 in row)
    cw = (CW - Inches(0.2)) / 3
    ch = Inches(0.65)
    for i, (lbl, val) in enumerate([("ФОРМАТ", "Расчёт затрат"), ("ДАТА", "Февраль 2026"), ("ФОКУС", "Только бэкофис")]):
        cx = M + i * (cw + Inches(0.1))
        card(s, cx, y, cw, ch, border=BORDER)
        txt(s, cx + Inches(0.1), y + Inches(0.07), cw, Inches(0.15), lbl, size=6, color=TEXT_MUTED)
        txt(s, cx + Inches(0.1), y + Inches(0.28), cw, Inches(0.25), val, size=9, color=WHITE, bold=True)

    # cover footer
    fh = Inches(0.35)
    fr = s.shapes.add_shape(1, 0, SLIDE_H - fh, SLIDE_W, fh)
    fr.fill.solid()
    fr.fill.fore_color.rgb = BG_CARD
    fr.line.fill.background()
    txt(s, M, SLIDE_H - fh + Inches(0.06), Inches(4), Inches(0.2),
        "НЕЙРОИНФОРМ · neuroinform.ru", size=7, color=TEXT_MUTED)
    txt(s, SLIDE_W - M - Inches(1.5), SLIDE_H - fh + Inches(0.06), Inches(1.5), Inches(0.2),
        "Конфиденциально", size=7, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)

    # ==================== SLIDE 2: ЗАДАЧИ ====================
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_top_bar(s)
    y = Inches(0.3)
    txt(s, M, y, Inches(1.5), Inches(0.35), "01", size=20, color=PRIMARY, bold=True)
    y += Inches(0.32)
    txt(s, M, y, CW, Inches(0.35), "Задачи автоматизации бэкофиса", size=15, color=WHITE, bold=True)
    y += Inches(0.45)
    txt(s, M, y, CW, Inches(0.5),
        "Агентская система — набор LLM-агентов, каждый отвечает за свой участок "
        "бизнес-процесса. Агенты работают автономно, взаимодействуют друг с другом "
        "и с внешними системами (CRM, почта, Telegram, 1С).", size=8.5, color=TEXT_SEC)
    y += Inches(0.55)

    # Воронка продаж
    ch1 = Inches(1.55)
    card(s, M, y, CW, ch1, left_bar=PRIMARY)
    txt(s, M + Inches(0.15), y + Inches(0.08), CW, Inches(0.2),
        "Воронка продаж", size=10, color=WHITE, bold=True)
    txt_multi(s, M + Inches(0.15), y + Inches(0.32), CW - Inches(0.3), Inches(1.1), [
        "•  Автоматическая квалификация входящих лидов (почта, формы, Telegram)",
        "•  Обогащение карточки клиента: парсинг сайта, ИНН, отрасль, размер",
        "•  Скоринг и приоритизация — кому звонить первым",
        "•  Напоминания менеджерам о просроченных этапах воронки",
        "•  Еженедельная аналитика: конверсии, узкие места, прогноз выручки",
    ], size=8, color=TEXT_SEC)
    y += ch1 + Inches(0.1)

    # ТКП + Документооборот side by side
    hw = (CW - Inches(0.12)) / 2
    ch2 = Inches(1.45)
    card(s, M, y, hw, ch2, left_bar=PRIMARY)
    txt(s, M + Inches(0.15), y + Inches(0.08), hw, Inches(0.2),
        "Формирование ТКП", size=10, color=WHITE, bold=True)
    txt_multi(s, M + Inches(0.15), y + Inches(0.32), hw - Inches(0.25), Inches(1.0), [
        "•  Генерация по шаблону из сделки",
        "•  Подбор кейсов и отзывов",
        "•  Расчёт стоимости по прайсу",
        "•  Вёрстка в PDF, отправка",
        "•  Версионирование",
    ], size=8, color=TEXT_SEC)

    x2 = M + hw + Inches(0.12)
    card(s, x2, y, hw, ch2, left_bar=PRIMARY)
    txt(s, x2 + Inches(0.15), y + Inches(0.08), hw, Inches(0.2),
        "Документооборот", size=10, color=WHITE, bold=True)
    txt_multi(s, x2 + Inches(0.15), y + Inches(0.32), hw - Inches(0.25), Inches(1.0), [
        "•  Маршрутизация на согласование",
        "•  Напоминания о дедлайнах",
        "•  Автозаполнение шаблонов",
        "•  Контроль исполнения",
        "•  Эскалация при нарушении SLA",
    ], size=8, color=TEXT_SEC)
    y += ch2 + Inches(0.1)

    # Система знаний
    ch3 = Inches(1.2)
    card(s, M, y, CW, ch3, left_bar=PRIMARY)
    txt(s, M + Inches(0.15), y + Inches(0.08), CW, Inches(0.2),
        "Система знаний с языковым интерфейсом", size=10, color=WHITE, bold=True)
    txt_multi(s, M + Inches(0.15), y + Inches(0.32), CW - Inches(0.3), Inches(0.8), [
        "•  RAG-чат поверх корпоративной базы знаний (регламенты, инструкции, FAQ)",
        "•  Ответы: «Какой порядок согласования договоров от 500 тыс.?»",
        "•  Поиск по переписке и протоколам совещаний",
        "•  Онбординг новых сотрудников — интерактивный гид по процессам",
    ], size=8, color=TEXT_SEC)

    add_footer(s, FTR, 2)

    # ==================== SLIDE 3: НАГРУЗКА И СТЕК ====================
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_top_bar(s)
    y = Inches(0.3)
    txt(s, M, y, Inches(1.5), Inches(0.35), "02", size=20, color=PRIMARY, bold=True)
    y += Inches(0.32)
    txt(s, M, y, CW, Inches(0.35), "Оценка нагрузки и технологический стек", size=15, color=WHITE, bold=True)
    y += Inches(0.5)

    # Token table in card
    token_data = [
        ["Агент / задача", "Запр./день", "Токенов/мес"],
        ["Квалификация лидов + скоринг", "10-20", "~1.5M"],
        ["Генерация ТКП", "3-5", "~2M"],
        ["Документооборот (маршрутизация, шаблоны)", "15-25", "~1.5M"],
        ["RAG-чат (сотрудники, ~20 человек)", "30-50", "~3M"],
        ["Аналитика и отчёты (еженедельные)", "~2", "~0.5M"],
        ["ИТОГО", "60-100", "~8-10M"],
    ]
    tbl_rows = len(token_data)
    tbl_h_est = Inches(0.28) * tbl_rows
    card_h = tbl_h_est + Inches(0.7)
    card(s, M, y, CW, card_h, border=PRIMARY)
    txt(s, M + Inches(0.12), y + Inches(0.08), CW, Inches(0.2),
        "Оценка потребления токенов (в месяц)", size=10, color=WHITE, bold=True)
    sh, th = styled_table(s, M + Inches(0.12), y + Inches(0.35), CW - Inches(0.24),
                          token_data, col_pcts=[0.55, 0.2, 0.25])
    bold_last_row(sh, token_data)
    txt(s, M + Inches(0.12), y + card_h - Inches(0.22), CW, Inches(0.18),
        "Оценка для ~20 человек, ~50 сделок/мес. При росте — линейное масштабирование.",
        size=7, color=TEXT_MUTED, italic=True)
    y += card_h + Inches(0.15)

    # Tech stack table
    txt(s, M, y, CW, Inches(0.25), "Технологический стек", size=10, color=WHITE, bold=True)
    y += Inches(0.3)
    stack_data = [
        ["Компонент", "Технология", "Назначение"],
        ["LLM", "GigaChat API / Qwen 32B", "Генерация, анализ, чат"],
        ["Embeddings", "multilingual-e5-large", "Векторизация для RAG"],
        ["Векторная БД", "pgvector (PostgreSQL)", "Хранение эмбеддингов"],
        ["Агентский фреймворк", "OpenClaw", "Оркестрация агентов"],
        ["Интеграции", "Telegram, SMTP, 1С API", "Каналы взаимодействия"],
        ["Очередь задач", "Celery + Redis", "Асинхронные задачи"],
        ["PDF-генерация", "Puppeteer / WeasyPrint", "Вёрстка ТКП"],
    ]
    _, sth = styled_table(s, M, y, CW, stack_data, col_pcts=[0.25, 0.38, 0.37])
    y += sth + Inches(0.2)

    # Highlight
    hlh = Inches(0.55)
    highlight(s, M, y, CW, hlh)
    txt(s, M + Inches(0.12), y + Inches(0.08), CW - Inches(0.24), Inches(0.4),
        "Особенность: агентские задачи — короткие запросы (500-3000 токенов), "
        "не требующие GPU. Облачные API полностью покрывают потребности.",
        size=8.5, color=WHITE, bold=True)
    add_footer(s, FTR, 3)

    # ==================== SLIDE 4: СТОИМОСТЬ API ====================
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_top_bar(s)
    y = Inches(0.3)
    txt(s, M, y, Inches(1.5), Inches(0.35), "03", size=20, color=PRIMARY, bold=True)
    y += Inches(0.32)
    txt(s, M, y, CW, Inches(0.35), "Стоимость: облачные API", size=15, color=WHITE, bold=True)
    y += Inches(0.45)
    txt(s, M, y, CW, Inches(0.4),
        "Для агентской автоматизации облачные API — оптимальный вариант: "
        "нет капитальных затрат, оплата по потреблению, мгновенное масштабирование.",
        size=8.5, color=TEXT_SEC)
    y += Inches(0.45)

    api_data = [
        ["Провайдер", "₽ за 1M tok", "Контекст", "~8-10M/мес"],
        ["GigaChat 2 Lite", "65 ₽ (1B)", "8K", "~520-650 ₽"],
        ["GigaChat 2 Pro", "500 ₽ (1B)", "32K", "~4-5 тыс ₽"],
        ["GigaChat 2 Max", "650 ₽ (1B)", "128K", "~5.2-6.5 тыс ₽"],
        ["YandexGPT 3 Lite", "200 ₽", "8K", "~1.6-2 тыс ₽"],
        ["YandexGPT 3 Pro", "1 200 ₽", "32K", "~9.6-12 тыс ₽"],
    ]
    _, ath = styled_table(s, M, y, CW, api_data, col_pcts=[0.32, 0.23, 0.15, 0.30])
    y += ath + Inches(0.2)

    # Two cards: current vs growth
    hw = (CW - Inches(0.12)) / 2
    ch = Inches(1.75)
    # Current
    card(s, M, y, hw, ch, border=PRIMARY)
    txt(s, M + Inches(0.1), y + Inches(0.08), hw, Inches(0.2),
        "Текущий объём", size=10, color=WHITE, bold=True)
    txt(s, M + Inches(0.1), y + Inches(0.32), hw, Inches(0.15),
        "~20 сотрудников, ~50 сделок/мес", size=7.5, color=PRIMARY)
    txt_multi(s, M + Inches(0.1), y + Inches(0.52), hw - Inches(0.2), Inches(0.5), [
        "Токенов/мес:  ~8-10M",
        "GigaChat 2 Max:  5 200 — 6 500 ₽",
        "GigaChat 2 Pro:  4 000 — 5 000 ₽",
    ], size=8, color=TEXT_SEC)
    txt(s, M + Inches(0.1), y + Inches(1.2), hw, Inches(0.35),
        "~5 000 — 6 500 ₽/мес", size=14, color=PRIMARY, bold=True)

    # Growth
    x2 = M + hw + Inches(0.12)
    card(s, x2, y, hw, ch, border=PRIMARY_HOVER)
    txt(s, x2 + Inches(0.1), y + Inches(0.08), hw, Inches(0.2),
        "При росте ×5", size=10, color=WHITE, bold=True)
    txt(s, x2 + Inches(0.1), y + Inches(0.32), hw, Inches(0.15),
        "~100 сотрудников, ~250 сделок/мес", size=7.5, color=PRIMARY_HOVER)
    txt_multi(s, x2 + Inches(0.1), y + Inches(0.52), hw - Inches(0.2), Inches(0.5), [
        "Токенов/мес:  ~40-50M",
        "GigaChat 2 Max:  26-32.5 тыс ₽",
        "GigaChat 2 Pro:  20-25 тыс ₽",
    ], size=8, color=TEXT_SEC)
    txt(s, x2 + Inches(0.1), y + Inches(1.2), hw, Inches(0.35),
        "~25 — 32.5 тыс ₽/мес", size=14, color=PRIMARY_HOVER, bold=True)
    y += ch + Inches(0.12)

    # Доп. затраты
    dh = Inches(0.85)
    card(s, M, y, CW, dh, left_bar=PRIMARY)
    txt(s, M + Inches(0.15), y + Inches(0.07), CW, Inches(0.18),
        "Дополнительные затраты (не зависят от LLM-провайдера)", size=9, color=WHITE, bold=True)
    txt_multi(s, M + Inches(0.15), y + Inches(0.3), CW - Inches(0.3), Inches(0.5), [
        "•  VPS для агентов и RAG: 4 vCPU / 16 GB — ~3 000-5 000 ₽/мес",
        "•  PostgreSQL + pgvector: managed DB — ~2 000-4 000 ₽/мес",
        "•  Redis: включён в VPS",
    ], size=8, color=TEXT_SEC)
    y += dh + Inches(0.12)

    # Итого highlight
    hlh = Inches(0.6)
    highlight(s, M, y, CW, hlh)
    txt(s, M + Inches(0.12), y + Inches(0.06), CW - Inches(0.24), Inches(0.22),
        "Итого инфраструктура: ~10 000 — 16 000 ₽/мес", size=12, color=WHITE, bold=True)
    txt(s, M + Inches(0.12), y + Inches(0.32), CW - Inches(0.24), Inches(0.2),
        "LLM API (~5-6.5 тыс.) + VPS (~3-5 тыс.) + БД (~2-4 тыс.). Без капитальных затрат.",
        size=8, color=WHITE)
    add_footer(s, FTR, 4)

    # ==================== SLIDE 5: СРАВНЕНИЕ ====================
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_top_bar(s)
    y = Inches(0.3)
    txt(s, M, y, Inches(1.5), Inches(0.35), "04", size=20, color=PRIMARY, bold=True)
    y += Inches(0.32)
    txt(s, M, y, CW, Inches(0.35), "Альтернатива: собственная LLM", size=15, color=WHITE, bold=True)
    y += Inches(0.45)
    txt(s, M, y, CW, Inches(0.45),
        "Собственная инфраструктура для только бэкофис-агентов экономически нецелесообразна. "
        "Однако если уже есть GPU-сервер для других задач, агенты используют его бесплатно.",
        size=8.5, color=TEXT_SEC)
    y += Inches(0.5)

    cmp_data = [
        ["Параметр", "Облачный API", "Аренда GPU", "Свой сервер"],
        ["Стоимость/мес", "10-16 тыс ₽", "50-100 тыс ₽", "~0 (CAPEX)"],
        ["CAPEX", "0", "0", "1.2-4.2 млн ₽"],
        ["Время запуска", "1-2 дня", "3-5 дней", "2-6 недель"],
        ["Контроль данных", "Средний", "Частичный", "Полный"],
        ["Масштабирование", "Мгновенное", "Среднее", "Сложное"],
        ["Обслуживание", "Не требуется", "Минимальное", "Постоянное"],
        ["Окупаемость", "—", "—", ">5 лет *"],
    ]
    ch = Inches(0.28) * len(cmp_data) + Inches(0.6)
    card(s, M, y, CW, ch, border=BORDER)
    txt(s, M + Inches(0.12), y + Inches(0.08), CW, Inches(0.2),
        "Сравнение вариантов", size=10, color=WHITE, bold=True)
    styled_table(s, M + Inches(0.12), y + Inches(0.35), CW - Inches(0.24),
                 cmp_data, col_pcts=[0.25, 0.25, 0.25, 0.25])
    txt(s, M + Inches(0.12), y + ch - Inches(0.2), CW, Inches(0.15),
        "* окупаемость при нагрузке только от бэкофис-агентов нецелесообразна",
        size=6.5, color=TEXT_MUTED, italic=True)
    y += ch + Inches(0.15)

    # Вывод
    hlh = Inches(0.55)
    highlight(s, M, y, CW, hlh)
    txt(s, M + Inches(0.12), y + Inches(0.06), CW - Inches(0.24), Inches(0.4),
        "Вывод: для автоматизации бэкофиса облачный API — однозначно лучший выбор. "
        "Затраты в 100× меньше стоимости собственного сервера.",
        size=9, color=WHITE, bold=True)
    y += hlh + Inches(0.12)

    # Когда свой сервер
    ch = Inches(1.0)
    card(s, M, y, CW, ch, left_bar=PRIMARY)
    txt(s, M + Inches(0.15), y + Inches(0.07), CW, Inches(0.18),
        "Когда имеет смысл собственный сервер", size=9, color=WHITE, bold=True)
    txt_multi(s, M + Inches(0.15), y + Inches(0.28), CW - Inches(0.3), Inches(0.65), [
        "•  Агенты — часть общей LLM-инфраструктуры (КиберМонитор + транскрибация)",
        "•  Жёсткие требования к контролю данных (конфиденциальные договоры)",
        "•  Рост до 500+ сотрудников — API дороже 50 тыс. ₽/мес",
    ], size=8, color=TEXT_SEC)
    add_footer(s, FTR, 5)

    # ==================== SLIDE 6: ДОРОЖНАЯ КАРТА ====================
    s = prs.slides.add_slide(blank)
    set_slide_bg(s)
    add_top_bar(s)
    y = Inches(0.3)
    txt(s, M, y, Inches(1.5), Inches(0.35), "05", size=20, color=PRIMARY, bold=True)
    y += Inches(0.32)
    txt(s, M, y, CW, Inches(0.35), "Рекомендация и дорожная карта", size=15, color=WHITE, bold=True)
    y += Inches(0.5)

    roadmap = [
        ("Неделя 1-2 · MVP на облачном API",
         "Инфраструктура и первые агенты",
         "Развёртывание VPS, PostgreSQL + pgvector, Redis, OpenClaw. Подключение GigaChat API. "
         "Запуск агентов: квалификация лидов, генерация ТКП, RAG-чат. "
         "Интеграция с Telegram и CRM. Затраты: ~10-16 тыс. ₽/мес."),
        ("Неделя 3-4 · Расширение",
         "Документооборот и согласования",
         "Маршрутизация документов. Автозаполнение шаблонов. "
         "Контроль исполнения поручений. Интеграция с 1С и почтой. "
         "Наполнение базы знаний корпоративными документами."),
        ("Месяц 2-3 · Оптимизация",
         "Аналитика, обучение, снижение затрат",
         "Еженедельные отчёты по воронке, дашборд активности агентов. "
         "Оптимизация промптов, снижение расхода токенов. "
         "Рутинные задачи на GigaChat Lite. Обучение сотрудников."),
        ("Месяц 4+ · Масштабирование",
         "Рост и оценка миграции",
         "Подключение новых отделов и процессов. При росте >50 тыс. ₽/мес — "
         "оценить миграцию на собственную LLM при наличии GPU-сервера."),
    ]
    for period, title, desc in roadmap:
        rh = Inches(1.35)
        card(s, M, y, CW, rh, left_bar=PRIMARY)
        txt(s, M + Inches(0.15), y + Inches(0.08), CW - Inches(0.3), Inches(0.18),
            period, size=8, color=PRIMARY, bold=True)
        txt(s, M + Inches(0.15), y + Inches(0.28), CW - Inches(0.3), Inches(0.22),
            title, size=10, color=WHITE, bold=True)
        txt(s, M + Inches(0.15), y + Inches(0.52), CW - Inches(0.3), Inches(0.7),
            desc, size=8, color=TEXT_SEC)
        y += rh + Inches(0.1)

    # branding
    y += Inches(0.15)
    br = s.shapes.add_shape(1, M, y, CW, Inches(0.55))
    br.fill.background()
    br.line.color.rgb = BORDER
    br.line.width = Pt(1)
    txt(s, M, y + Inches(0.08), CW, Inches(0.2),
        "НЕЙРОИНФОРМ", size=10, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
    txt(s, M, y + Inches(0.28), CW, Inches(0.18),
        "neuroinform.ru · Цены актуальны на февраль 2026 · Требуют уточнения у провайдеров",
        size=7, color=TEXT_MUTED, align=PP_ALIGN.CENTER)
    add_footer(s, FTR, 6)

    prs.save(output_path)
    print(f"✓ PPTX создан: {output_path}")


if __name__ == "__main__":
    import sys
    out = sys.argv[1] if len(sys.argv) > 1 else "output.pptx"
    logo = sys.argv[2] if len(sys.argv) > 2 else None
    build_backoffice_pptx(out, logo)
