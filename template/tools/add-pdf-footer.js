#!/usr/bin/env node
/**
 * Добавляет running footer на указанные страницы PDF.
 *
 * Использование:
 *   node add-pdf-footer.js input.pdf output.pdf [опции]
 *
 * Опции:
 *   --left "Текст слева"       (по умолчанию: пусто)
 *   --skip-first N              (пропустить первые N страниц, по умолчанию 2)
 *   --skip-last N               (пропустить последние N страниц, по умолчанию 1)
 *   --color "r,g,b"             (0-1, по умолчанию 0.42,0.45,0.50)
 *   --accent-color "r,g,b"     (для разделителя ·, по умолчанию 0.87,0.09,0.11)
 *   --line-color "r,g,b"       (цвет линии, по умолчанию 0.82,0.84,0.86)
 *   --font-path "/path/to.ttf" (по умолчанию: Arial)
 *   --font-size N               (по умолчанию: 7)
 *   --margin-bottom N           (мм от низа страницы, по умолчанию 6)
 *   --margin-side N             (мм от краёв, по умолчанию 18)
 */

const { PDFDocument, rgb } = require('pdf-lib');
const fontkit = require('@pdf-lib/fontkit');
const fs = require('fs');
const path = require('path');

function parseArgs(argv) {
    const args = argv.slice(2);
    const opts = {
        input: null,
        output: null,
        left: '',
        skipFirst: 2,
        skipLast: 1,
        color: [0.42, 0.45, 0.50],
        accentColor: [0.87, 0.09, 0.11],
        lineColor: [0.82, 0.84, 0.86],
        fontPath: '/System/Library/Fonts/Supplemental/Arial.ttf',
        fontSize: 7,
        marginBottom: 6,   // mm
        marginSide: 18,    // mm
    };

    const positional = [];
    for (let i = 0; i < args.length; i++) {
        if (args[i] === '--left') opts.left = args[++i];
        else if (args[i] === '--skip-first') opts.skipFirst = parseInt(args[++i]);
        else if (args[i] === '--skip-last') opts.skipLast = parseInt(args[++i]);
        else if (args[i] === '--color') opts.color = args[++i].split(',').map(Number);
        else if (args[i] === '--accent-color') opts.accentColor = args[++i].split(',').map(Number);
        else if (args[i] === '--line-color') opts.lineColor = args[++i].split(',').map(Number);
        else if (args[i] === '--font-path') opts.fontPath = args[++i];
        else if (args[i] === '--font-size') opts.fontSize = parseFloat(args[++i]);
        else if (args[i] === '--margin-bottom') opts.marginBottom = parseFloat(args[++i]);
        else if (args[i] === '--margin-side') opts.marginSide = parseFloat(args[++i]);
        else positional.push(args[i]);
    }

    opts.input = positional[0];
    opts.output = positional[1] || positional[0]; // in-place if no output
    return opts;
}

// mm → PDF points (1mm = 2.83465pt)
const mm = (v) => v * 2.83465;

async function addFooters(opts) {
    const pdfBytes = fs.readFileSync(opts.input);
    const pdfDoc = await PDFDocument.load(pdfBytes);
    pdfDoc.registerFontkit(fontkit);

    // Embed font with Cyrillic support
    const fontBytes = fs.readFileSync(opts.fontPath);
    const font = await pdfDoc.embedFont(fontBytes);

    const pages = pdfDoc.getPages();
    const total = pages.length;
    const startIdx = opts.skipFirst;
    const endIdx = total - opts.skipLast;

    const textColor = rgb(...opts.color);
    const accentColor = rgb(...opts.accentColor);
    const lineColor = rgb(...opts.lineColor);
    const yText = mm(opts.marginBottom);
    const yLine = yText + opts.fontSize + 4;
    const xLeft = mm(opts.marginSide);

    console.log(`Добавляю footer на страницы ${startIdx + 1}–${endIdx} из ${total}...`);

    for (let i = startIdx; i < endIdx; i++) {
        const page = pages[i];
        const { width } = page.getSize();
        const xRight = width - mm(opts.marginSide);

        // Separator line
        page.drawLine({
            start: { x: xLeft, y: yLine },
            end: { x: xRight, y: yLine },
            thickness: 0.5,
            color: lineColor,
        });

        // Left text
        if (opts.left) {
            // Split by · to color the dot differently
            const parts = opts.left.split('·');
            let xCursor = xLeft;

            for (let p = 0; p < parts.length; p++) {
                const text = parts[p].trim();
                if (text) {
                    page.drawText(text, {
                        x: xCursor,
                        y: yText,
                        size: opts.fontSize,
                        font,
                        color: textColor,
                    });
                    xCursor += font.widthOfTextAtSize(text, opts.fontSize);
                }
                // Draw · separator between parts
                if (p < parts.length - 1) {
                    const dot = ' · ';
                    const spacedDot = dot;
                    // Space before dot
                    xCursor += font.widthOfTextAtSize(' ', opts.fontSize);
                    page.drawText('·', {
                        x: xCursor,
                        y: yText,
                        size: opts.fontSize,
                        font,
                        color: accentColor,
                    });
                    xCursor += font.widthOfTextAtSize('· ', opts.fontSize);
                }
            }
        }

        // Page number (right-aligned)
        const pageNumStr = String(i + 1);
        const numWidth = font.widthOfTextAtSize(pageNumStr, opts.fontSize);
        page.drawText(pageNumStr, {
            x: xRight - numWidth,
            y: yText,
            size: opts.fontSize,
            font,
            color: textColor,
        });
    }

    const modifiedBytes = await pdfDoc.save();
    fs.writeFileSync(opts.output, modifiedBytes);
    console.log(`✓ Footer добавлен: ${path.basename(opts.output)}`);
}

const opts = parseArgs(process.argv);
if (!opts.input) {
    console.log('Использование: node add-pdf-footer.js input.pdf [output.pdf] [--left "Текст"] [--skip-first N] [--skip-last N]');
    process.exit(1);
}

addFooters(opts).catch(err => {
    console.error('Ошибка:', err.message);
    process.exit(1);
});
