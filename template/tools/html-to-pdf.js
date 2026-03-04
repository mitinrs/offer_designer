#!/usr/bin/env node
/**
 * Конвертер готового HTML в PDF
 *
 * Использование:
 *   node html-to-pdf.js input.html output.pdf
 */

const puppeteer = require('puppeteer');
const fs = require('fs');
const path = require('path');

async function htmlToPDF(htmlPath, outputPath) {
    // Проверка входного файла
    if (!fs.existsSync(htmlPath)) {
        console.error(`HTML файл не найден: ${htmlPath}`);
        process.exit(1);
    }

    const absoluteHtmlPath = path.resolve(htmlPath);
    const absoluteOutputPath = path.resolve(outputPath);

    console.log(`Конвертация: ${path.basename(htmlPath)} → ${path.basename(outputPath)}`);
    console.log('Запуск браузера...');

    const browser = await puppeteer.launch({
        headless: 'new',
        args: ['--no-sandbox', '--disable-setuid-sandbox']
    });

    try {
        const page = await browser.newPage();

        // Загружаем HTML через file:// протокол
        await page.goto(`file://${absoluteHtmlPath}`, {
            waitUntil: 'networkidle0',
            timeout: 60000
        });

        console.log('Генерация PDF...');

        await page.pdf({
            path: absoluteOutputPath,
            format: 'A4',
            printBackground: true,
            margin: { top: 0, right: 0, bottom: 0, left: 0 },
            preferCSSPageSize: true
        });

        console.log(`✓ PDF создан: ${absoluteOutputPath}`);
    } catch (error) {
        console.error('Ошибка генерации:', error.message);
        process.exit(1);
    } finally {
        await browser.close();
    }
}

// CLI
const args = process.argv.slice(2);

if (args.length < 2) {
    console.log('Использование: node html-to-pdf.js <input.html> <output.pdf>');
    process.exit(1);
}

const [htmlPath, outputPath] = args;

htmlToPDF(htmlPath, outputPath).catch(err => {
    console.error('Критическая ошибка:', err.message);
    process.exit(1);
});
