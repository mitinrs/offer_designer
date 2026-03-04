#!/usr/bin/env node
/**
 * Генератор PDF коммерческих предложений
 *
 * Установка: npm install puppeteer
 *
 * Использование:
 *   node generate-pdf.js                           # данные по умолчанию → output.pdf
 *   node generate-pdf.js data-usi.json             # кастомные данные → output.pdf
 *   node generate-pdf.js data-usi.json kp-usi.pdf  # кастомные данные → kp-usi.pdf
 *   node generate-pdf.js --template kp-custom.html data.json out.pdf  # кастомный шаблон
 *   node generate-pdf.js --list-vars               # показать все переменные шаблона
 *   node generate-pdf.js --validate data.json      # проверить JSON на полноту
 */

const puppeteer = require('puppeteer');
const fs = require('fs');
const path = require('path');

// Данные по умолчанию (пример для ЮСИ)
const defaultData = {
    // Мета
    DOCUMENT_TITLE: "Коммерческое предложение",
    COVER_IMAGE_URL: "https://gk-usi.ru/assets/cache/images/mkr/ermitazh-2000x-349.jpg?v=1756735637",

    // Титульная страница
    MAIN_TITLE: "КОММЕРЧЕСКОЕ ПРЕДЛОЖЕНИЕ",
    SUBTITLE: "Этап 1 — «Процессы и организационная структура»",
    COMPANY: "ООО «СОЛАРИС»",
    CONTACT_NAME: "Митин Роман",
    PHONE: "+7 (926) 563-38-66",
    EMAIL: "mitinrs@gmail.com",

    // Страница 1
    PAGE_1_TITLE: "Этап 1 — «Процессы и организационная структура»",
    PAGE_1_LEAD: "Предложение для ГК «ЮгСтройИнвест» по формированию управленческого фундамента.",

    SECTION_1_TITLE: "Управленческий смысл этапа",
    SECTION_1_TEXT: "Цель этапа — сформировать управляемую и масштабируемую модель бизнеса.",
    SECTION_1_BULLET_1: "непредсказуемость результатов",
    SECTION_1_BULLET_2: "размытость ответственности",
    SECTION_1_BULLET_3: "фрагментированность данных",

    SECTION_2_TITLE: "Задачи этапа",
    SECTION_2_TEXT: "Этап решает четыре ключевые задачи:",

    TABLE_COL_1: "Задача",
    TABLE_COL_2: "Описание",
    TABLE_ROW_1_COL_1: "Стандартизация процессов",
    TABLE_ROW_1_COL_2: "Фиксирование единых правил работы и точек контроля",
    TABLE_ROW_2_COL_1: "Проектирование ответственности",
    TABLE_ROW_2_COL_2: "Кто принимает решения, на основе каких данных",

    // Страница 2
    PAGE_2_TITLE: "План работ и результаты",

    SECTION_3_TITLE: "Логика и формат работ (3 месяца)",

    STAGE_1_TITLE: "Месяц 1 — интервью, сбор данных",
    STAGE_1_ITEM_1: "интервью с топ-менеджментом",
    STAGE_1_ITEM_2: "анализ регламентов и НСИ",
    STAGE_1_ITEM_3: "выявление узких мест",

    STAGE_2_TITLE: "Месяц 2 — диагностика и проектирование",
    STAGE_2_ITEM_1: "сопоставление as-is и целевой модели",
    STAGE_2_ITEM_2: "проектирование контура решений",
    STAGE_2_ITEM_3: "формирование требований к НСИ",

    SECTION_4_TITLE: "Результаты этапа",

    CARD_1_TITLE: "Управленческие результаты",
    CARD_1_ITEM_1: "предсказуемость проектов",
    CARD_1_ITEM_2: "прозрачная ответственность",
    CARD_1_ITEM_3: "готовность к цифровизации",

    CARD_2_TITLE: "Материальные артефакты",
    CARD_2_ITEM_1: "описание процессов as-is и to-be",
    CARD_2_ITEM_2: "матрицы RACI",
    CARD_2_ITEM_3: "регламенты и дорожная карта",

    HIGHLIGHT_TITLE: "Что даёт компании:",
    HIGHLIGHT_TEXT: "Управляемая модель, которая выдерживает рост и обеспечивает предсказуемость."
};

// Обязательные поля (без них PDF будет с пустотами)
const requiredFields = [
    'DOCUMENT_TITLE', 'MAIN_TITLE', 'SUBTITLE', 'COMPANY',
    'CONTACT_NAME', 'PHONE', 'EMAIL', 'PAGE_1_TITLE', 'PAGE_1_LEAD'
];

function showHelp() {
    console.log(`
Генератор PDF коммерческих предложений

Использование:
  node generate-pdf.js [data.json] [output.pdf]
  node generate-pdf.js --list-vars
  node generate-pdf.js --validate data.json

Опции:
  --list-vars      Показать все переменные шаблона
  --validate FILE  Проверить JSON на полноту данных
  --help, -h       Показать эту справку

Примеры:
  node generate-pdf.js                           # → output.pdf с данными по умолчанию
  node generate-pdf.js data-usi.json             # → output.pdf с кастомными данными
  node generate-pdf.js data-usi.json kp-usi.pdf  # → kp-usi.pdf с кастомными данными
`);
}

function listVariables() {
    console.log('Переменные шаблона:\n');
    console.log('ОБЯЗАТЕЛЬНЫЕ:');
    requiredFields.forEach(f => console.log(`  {{${f}}}`));
    console.log('\nОПЦИОНАЛЬНЫЕ:');
    Object.keys(defaultData)
        .filter(f => !requiredFields.includes(f))
        .forEach(f => console.log(`  {{${f}}}`));
}

function validateData(dataPath) {
    if (!fs.existsSync(dataPath)) {
        console.error(`Файл не найден: ${dataPath}`);
        process.exit(1);
    }

    let data;
    try {
        data = JSON.parse(fs.readFileSync(dataPath, 'utf8'));
    } catch (e) {
        console.error(`Ошибка парсинга JSON: ${e.message}`);
        process.exit(1);
    }

    const missing = requiredFields.filter(f => !data[f]);

    if (missing.length > 0) {
        console.log('ВНИМАНИЕ: Отсутствуют обязательные поля:');
        missing.forEach(f => console.log(`  - ${f}`));
        console.log('\nДобавьте их в JSON или будут использованы значения по умолчанию.');
    } else {
        console.log('✓ Все обязательные поля заполнены');
    }

    // Проверка на незнакомые поля
    const knownFields = Object.keys(defaultData);
    const unknownFields = Object.keys(data).filter(f => !knownFields.includes(f));
    if (unknownFields.length > 0) {
        console.log('\nНовые поля (убедитесь что они есть в шаблоне):');
        unknownFields.forEach(f => console.log(`  - ${f}`));
    }
}

async function generatePDF(templatePath, dataPath, outputPath) {
    // Загрузка данных
    let data = { ...defaultData };
    if (dataPath && fs.existsSync(dataPath)) {
        try {
            const customData = JSON.parse(fs.readFileSync(dataPath, 'utf8'));
            data = { ...defaultData, ...customData };
            console.log(`Данные загружены из: ${dataPath}`);
        } catch (e) {
            console.error(`Ошибка чтения ${dataPath}: ${e.message}`);
            process.exit(1);
        }
    } else if (dataPath) {
        console.warn(`Файл ${dataPath} не найден, используются данные по умолчанию`);
    }

    // Проверка шаблона
    if (!fs.existsSync(templatePath)) {
        console.error(`Шаблон не найден: ${templatePath}`);
        process.exit(1);
    }

    // Чтение шаблона
    let html = fs.readFileSync(templatePath, 'utf8');

    // Подстановка переменных
    let unusedVars = [];
    for (const [key, value] of Object.entries(data)) {
        const regex = new RegExp(`{{${key}}}`, 'g');
        if (!regex.test(html)) {
            unusedVars.push(key);
        }
        html = html.replace(regex, value);
    }

    // Проверка на оставшиеся незаменённые переменные
    const unreplaced = html.match(/{{[A-Z_0-9]+}}/g);
    if (unreplaced) {
        console.warn('Незаменённые переменные в шаблоне:', [...new Set(unreplaced)].join(', '));
    }

    // Генерация PDF
    console.log('Запуск браузера...');
    const browser = await puppeteer.launch({
        headless: 'new',
        args: ['--no-sandbox', '--disable-setuid-sandbox']
    });

    try {
        const page = await browser.newPage();
        await page.setContent(html, { waitUntil: 'networkidle0', timeout: 30000 });

        await page.pdf({
            path: outputPath,
            format: 'A4',
            printBackground: true,
            margin: { top: 0, right: 0, bottom: 0, left: 0 },
            preferCSSPageSize: true
        });

        console.log(`\n✓ PDF создан: ${outputPath}`);
    } finally {
        await browser.close();
    }
}

// CLI
const args = process.argv.slice(2);

if (args.includes('--help') || args.includes('-h')) {
    showHelp();
    process.exit(0);
}

if (args.includes('--list-vars')) {
    listVariables();
    process.exit(0);
}

if (args.includes('--validate')) {
    const idx = args.indexOf('--validate');
    const dataPath = args[idx + 1];
    if (!dataPath) {
        console.error('Укажите путь к JSON после --validate');
        process.exit(1);
    }
    validateData(dataPath);
    process.exit(0);
}

// Обработка --template параметра
let templatePath = path.join(__dirname, 'reference.html');
let remainingArgs = args;

if (args.includes('--template')) {
    const idx = args.indexOf('--template');
    const customTemplate = args[idx + 1];
    if (!customTemplate) {
        console.error('Укажите путь к шаблону после --template');
        process.exit(1);
    }
    templatePath = path.join(__dirname, customTemplate);
    remainingArgs = args.filter((_, i) => i !== idx && i !== idx + 1);
}

const dataPath = remainingArgs[0] || null;
const outputPath = remainingArgs[1] || 'output.pdf';

generatePDF(templatePath, dataPath, outputPath).catch(err => {
    console.error('Ошибка генерации:', err.message);
    process.exit(1);
});
