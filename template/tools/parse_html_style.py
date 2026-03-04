#!/usr/bin/env python3
"""
Парсер CSS-стилей из HTML-эталонов.
Извлекает цвета, шрифты, скругления и другие параметры из CSS,
чтобы использовать их при генерации PPTX.

Пример использования:
    from parse_html_style import load_style

    style = load_style('template/html/lime.html')
    print(style['colors']['primary'])       # '#32cd32'
    print(style['font'])                    # 'Inter'
    print(style['corner_radius']['card'])   # 8  (px)
    print(style['corner_radius']['dcard'])  # 12 (px)
"""

import re
from pathlib import Path
from pptx.dml.color import RGBColor


def load_style(html_path):
    """
    Загрузить стиль из HTML-эталона.
    Возвращает словарь с цветами (RGBColor), шрифтом и скруглениями.
    """
    text = Path(html_path).read_text(encoding='utf-8')

    # Извлекаем содержимое <style>
    m = re.search(r'<style>(.*?)</style>', text, re.DOTALL)
    css = m.group(1) if m else ''

    colors = _parse_css_vars(css)
    font = _parse_font(css)
    radii = _parse_border_radii(css)

    return {
        'colors': colors,           # dict: name → RGBColor
        'colors_hex': _parse_css_vars_hex(css),  # dict: name → '#rrggbb'
        'font': font,               # str: название шрифта
        'corner_radius': radii,     # dict: class_name → px (int)
    }


def _parse_css_vars(css):
    """Извлечь :root CSS-переменные и сконвертировать в RGBColor."""
    hex_vars = _parse_css_vars_hex(css)
    result = {}
    for name, hex_val in hex_vars.items():
        rgb = _hex_to_rgb(hex_val)
        if rgb:
            result[name] = rgb
    return result


def _parse_css_vars_hex(css):
    """Извлечь :root CSS-переменные как hex-строки."""
    # Находим блок :root { ... }
    root_match = re.search(r':root\s*\{([^}]+)\}', css)
    if not root_match:
        return {}

    root_block = root_match.group(1)
    result = {}

    for m in re.finditer(r'--([\w-]+)\s*:\s*([^;]+);', root_block):
        name = m.group(1).strip()
        value = m.group(2).strip()

        # Только hex-цвета (#xxx или #xxxxxx)
        hex_match = re.match(r'^(#[0-9a-fA-F]{3,8})$', value)
        if hex_match:
            result[name] = _normalize_hex(hex_match.group(1))
            continue

        # rgba(...) → аппроксимация для PPTX (alpha применяется к RGB)
        rgba_match = re.match(
            r'^rgba\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*,\s*([\d.]+)\s*\)$', value
        )
        if rgba_match:
            r, g, b = int(rgba_match.group(1)), int(rgba_match.group(2)), int(rgba_match.group(3))
            a = float(rgba_match.group(4))
            # Аппроксимация: умножаем на альфу (как если фон чёрный)
            r, g, b = int(r * a), int(g * a), int(b * a)
            result[name] = f'#{r:02x}{g:02x}{b:02x}'

    return result


def _parse_font(css):
    """Извлечь основной шрифт из body { font-family: ... }."""
    m = re.search(r'body\s*\{[^}]*font-family\s*:\s*([^;]+);', css, re.DOTALL)
    if not m:
        return 'Segoe UI'

    fonts = m.group(1).strip()
    # Берём первый шрифт
    first = fonts.split(',')[0].strip().strip("'\"")
    return first


def _parse_border_radii(css):
    """
    Извлечь border-radius для ключевых классов.
    Возвращает dict: class_name → max_radius_px (int).
    """
    targets = [
        'card', 'dcard', 'lcard', 'highlight', 'stage',
        'cover-info-card', 'cover-badge', 'roadmap-item',
        'closing-contacts', 'closing-cta',
    ]
    result = {}

    for cls in targets:
        # Ищем .classname { ... border-radius: Xpx ... }
        pattern = rf'\.{re.escape(cls)}\s*\{{([^}}]+)\}}'
        m = re.search(pattern, css)
        if not m:
            continue

        block = m.group(1)
        br_match = re.search(r'border-radius\s*:\s*([^;]+);', block)
        if not br_match:
            continue

        # Парсим значение: "12px", "0 8px 8px 0", "20px"
        val = br_match.group(1).strip()
        px_values = re.findall(r'(\d+)px', val)
        if px_values:
            result[cls] = max(int(v) for v in px_values)

    return result


def _normalize_hex(hex_str):
    """Нормализовать hex: #abc → #aabbcc."""
    h = hex_str.lstrip('#')
    if len(h) == 3:
        h = ''.join(c * 2 for c in h)
    return f'#{h[:6]}'


def _hex_to_rgb(hex_str):
    """Сконвертировать hex (#rrggbb) в RGBColor."""
    h = hex_str.lstrip('#')
    if len(h) < 6:
        return None
    try:
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    except (ValueError, IndexError):
        return None


# ===== CLI для отладки =====
if __name__ == '__main__':
    import sys
    import json

    if len(sys.argv) < 2:
        print("Использование: python parse_html_style.py <path-to-html>")
        sys.exit(1)

    style = load_style(sys.argv[1])

    print("=== Цвета (hex) ===")
    for name, val in sorted(style['colors_hex'].items()):
        print(f"  --{name}: {val}")

    print(f"\n=== Шрифт ===\n  {style['font']}")

    print("\n=== Скругления (px) ===")
    for cls, px in sorted(style['corner_radius'].items()):
        print(f"  .{cls}: {px}px")
