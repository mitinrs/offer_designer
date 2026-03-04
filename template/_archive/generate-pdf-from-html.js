#!/usr/bin/env node
/**
 * Генератор PDF из готового HTML файла
 *
 * Использование:
 *   node generate-pdf-from-html.js <input.html> <output.pdf>
 */

const puppeteer = require('puppeteer');
const fs = require('fs');
const path = require('path');

async function generatePDF(htmlPath, outputPath) {
    // Проверка входного файла
    if (!fs.existsSync(htmlPath)) {
        console.error(`HTML файл не найден: ${htmlPath}`);
        process.exit(1);
    }

    // Конвертируем в абсолютный путь
    const absoluteHtmlPath = path.resolve(htmlPath);
    const absoluteOutputPath = path.resolve(outputPath);

    console.log(`Входной HTML: ${absoluteHtmlPath}`);
    console.log(`Выходной PDF: ${absoluteOutputPath}`);

    // Запуск браузера
    console.log('Запуск браузера...');
    const browser = await puppeteer.launch({
        headless: 'new',
        args: ['--no-sandbox', '--disable-setuid-sandbox']
    });

    try {
        const page = await browser.newPage();

        // Загружаем HTML файл через file:// протокол
        await page.goto(`file://${absoluteHtmlPath}`, {
            waitUntil: 'networkidle0',
            timeout: 30000
        });

        // Генерируем PDF
        await page.pdf({
            path: absoluteOutputPath,
            format: 'A4',
            printBackground: true,
            margin: { top: 0, right: 0, bottom: 0, left: 0 },
            preferCSSPageSize: true
        });

        console.log(`\n✓ PDF создан: ${absoluteOutputPath}`);
    } catch (error) {
        console.error('Ошибка при генерации PDF:', error.message);
        process.exit(1);
    } finally {
        await browser.close();
    }
}

// CLI
const args = process.argv.slice(2);

if (args.length < 2) {
    console.log(`
Использование:
  node generate-pdf-from-html.js <input.html> <output.pdf>

Пример:
  node generate-pdf-from-html.js ../Documents/Клиент/V1/2-КП.html ../Documents/Клиент/V1/КП.pdf
`);
    process.exit(1);
}

const htmlPath = args[0];
const outputPath = args[1];

generatePDF(htmlPath, outputPath).catch(err => {
    console.error('Ошибка:', err.message);
    process.exit(1);
});
