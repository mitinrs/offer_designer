#!/usr/bin/env node
/**
 * Проверка overflow страниц в HTML-документе перед генерацией PDF.
 *
 * Использование:
 *   node template/tools/check-overflow.js путь/к/файлу.html
 *
 * Проверяет каждый .page и .cover на переполнение контента.
 * Возвращает exit code 1 если есть overflow.
 */

const puppeteer = require('puppeteer');
const path = require('path');

const htmlFile = process.argv[2];
if (!htmlFile) {
    console.error('Использование: node check-overflow.js <файл.html>');
    process.exit(1);
}

const htmlPath = path.resolve(htmlFile);

(async () => {
    const browser = await puppeteer.launch({ headless: true });
    const page = await browser.newPage();

    await page.goto('file://' + htmlPath, { waitUntil: 'load' });

    const results = await page.evaluate(() => {
        const pages = document.querySelectorAll('.page, .cover');
        const issues = [];

        pages.forEach((el, i) => {
            const body = el.querySelector('.page-body, .cover-body, .closing-body');
            const footer = el.querySelector('.page-footer, .cover-footer');

            if (body) {
                const bodyRect = body.getBoundingClientRect();
                const footerRect = footer ? footer.getBoundingClientRect() : null;
                const pageRect = el.getBoundingClientRect();
                const A4_HEIGHT_PX = 297 * (96 / 25.4);

                const contentBottom = bodyRect.top + body.scrollHeight;
                const availableBottom = footerRect ? footerRect.top : (pageRect.top + A4_HEIGHT_PX);
                const overflow = contentBottom - availableBottom;

                issues.push({
                    page: i + 1,
                    cls: el.className,
                    contentHeight: Math.round(body.scrollHeight),
                    availableHeight: Math.round(availableBottom - bodyRect.top),
                    overflow: Math.round(overflow),
                    ok: overflow <= 0
                });
            }
        });

        return issues;
    });

    let hasIssues = false;
    results.forEach(r => {
        const status = r.ok ? '\u2713' : '\u2717 OVERFLOW';
        const extra = r.ok ? '' : ' (+' + r.overflow + 'px)';
        console.log(`Стр. ${r.page} [${r.cls}]: ${r.contentHeight}px / ${r.availableHeight}px ${status}${extra}`);
        if (!r.ok) hasIssues = true;
    });

    if (hasIssues) {
        console.log('\n\u2717 Есть страницы с overflow!');
    } else {
        console.log('\n\u2713 Все страницы в порядке.');
    }

    await browser.close();
    process.exit(hasIssues ? 1 : 0);
})();
