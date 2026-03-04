# Универсальный генератор документов

Система для создания профессиональных документов любого типа: КП, отчёты, договоры, сметы, презентации и произвольные.

## Скилл

- `/gendoc` — полный цикл генерации документа (конфигурация → текст → HTML → PDF/PPTX/DOCX)

## Структура

```
.claude/
├── agents/                    # Субагенты
│   ├── text-reviewer.md       # Бизнес-рецензент текста (этап 1)
│   └── ui-reviewer.md         # UI-рецензент дизайна (этап 2)
└── skills/gendoc/
    ├── SKILL.md               # Воркфлоу генерации
    └── types/                 # Требования по типам документов
        ├── kp.md              # Коммерческое предложение
        ├── report.md          # Отчёт
        ├── estimate.md        # Смета
        ├── contract.md        # Договор
        └── presentation.md    # Презентация

template/
├── html/                 # HTML-эталоны стилей
│   ├── reference.html         # Базовый нейтральный
│   ├── lime.html              # Лайм (зелёная, гибридная светлая/тёмная)
│   ├── neuroinform-dark.html  # Нейроинформ (тёмная, оранжевая)
│   └── solaris.html           # Соларис (синяя, светлая)
├── tools/                # Инструменты генерации
│   ├── html-to-pdf.js    # HTML → PDF (Puppeteer)
│   ├── pptx_helpers.py   # Хелперы для PPTX (python-pptx)
│   └── parse_html_style.py  # CSS-парсер: HTML-эталон → цвета, шрифт, скругления
├── covers/               # Изображения обложек
│   └── default.png
└── _archive/             # Архив старых скриптов

Documents/                # Сгенерированные документы (gitignored)
└── [Заказчик]/
    ├── brief.md          # Карточка клиента (переиспользуется)
    └── V1 DD.MM.YYYY HH-MM/
```

## Инструменты

```bash
# PDF из HTML
node template/tools/html-to-pdf.js input.html output.pdf

# PPTX — через Python-скрипт с хелперами
python3 скрипт.py output.pptx

# DOCX — через pandoc (теряет сложные стили)
pandoc input.html -o output.docx
```

## Добавление нового типа документа

Создай файл `.claude/skills/gendoc/types/{тип}.md` по образцу существующих. Укажи: вопросы интервью, обязательную структуру, правила, формат имени файла.

## Добавление нового стиля оформления

Создай HTML-эталон в `template/html/`. См. инструкцию в `template/html/_how-to-create-style.md`.

## Окружение

- Node.js 18+ и Puppeteer (для PDF)
- Python 3 и python-pptx (для PPTX)
- pandoc (для DOCX, опционально)
