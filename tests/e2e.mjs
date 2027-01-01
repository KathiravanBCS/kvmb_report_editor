/*
 * The whole chain in a real browser: docs app, example export server, and a stand-in for Gotenberg that
 * prints with the same Chrome. Needs `npm run build` first and Chrome or Edge installed (or CHROME_PATH).
 * Pass a folder as the first argument to keep the files and screenshots.
 */
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import puppeteer from 'puppeteer-core';
import { createServer as createVite } from 'vite';

import { generateDocxFile } from '../dist/server.js';

const CHROME = [
    process.env.CHROME_PATH,
    'C:/Program Files/Google/Chrome/Application/chrome.exe',
    'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe',
    '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
    '/usr/bin/google-chrome',
    '/usr/bin/chromium',
].find((path) => path && existsSync(path));
assert(CHROME, 'Chrome was not found; set CHROME_PATH.');

const out = resolve(process.argv[2] ?? mkdtempSync(join(tmpdir(), 'kvmb-e2e-')));
const downloads = join(out, 'downloads');
mkdirSync(downloads, { recursive: true });

const browser = await puppeteer.launch({ executablePath: CHROME, headless: true, defaultViewport: { width: 1440, height: 950 } });

// A browser of its own, so that printing does not take focus from the page under test.
const printing = await puppeteer.launch({ executablePath: CHROME, headless: true });
const gotenberg = createServer(async (request, response) => {
    const body = await new Response(request, { headers: { 'content-type': request.headers['content-type'] } }).formData();
    const printer = await printing.newPage();
    await printer.setContent(await body.get('files').text(), { waitUntil: 'load' });
    await printer.emulateMediaType('screen');
    const pdf = await printer.pdf({ width: `${body.get('paperWidth')}in`, height: `${body.get('paperHeight')}in`, printBackground: true });
    await printer.close();
    response.end(Buffer.from(pdf));
});
await new Promise((ready) => gotenberg.listen(0, '127.0.0.1', ready));

const exportServer = spawn(process.execPath, ['examples/export-server.mjs'], {
    env: { ...process.env, PORT: '8787', GOTENBERG_URL: `http://127.0.0.1:${gotenberg.address().port}` },
    stdio: ['ignore', 'pipe', 'inherit'],
});
await new Promise((ready) => exportServer.stdout.once('data', ready));

process.env.VITE_PDF_URL = '/api/export/pdf';
const vite = await createVite({ configFile: 'docs/vite.config.ts', server: { port: 5199, strictPort: true }, logLevel: 'error' });
await vite.listen();

const page = await browser.newPage();
const problems = [];
page.on('pageerror', (error) => problems.push(`page error: ${error.message}`));
page.on('console', (entry) => entry.type() == 'error' && problems.push(`console: ${entry.text()}`));
const session = await browser.target().createCDPSession();
await session.send('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: downloads });

const until = async (what, check, timeout = 30_000) => {
    const end = Date.now() + timeout;
    while (Date.now() < end) {
        const value = await check();
        if (value) return value;
        await new Promise((wait) => setTimeout(wait, 150));
    }
    await page.screenshot({ path: join(out, 'failure.png') });
    throw new Error(`Timed out waiting for ${what}. ${problems.join('\n')}`);
};
const downloaded = (extension) => {
    // Chrome overwrites a download of the same name, so an earlier one would pass for the new one.
    const matching = () => readdirSync(downloads).filter((file) => file.endsWith(extension));
    for (const name of matching()) rmSync(join(downloads, name));

    return () => {
        const [name] = matching();
        return name && readFileSync(join(downloads, name));
    };
};
const click = async (label) => {
    const clicked = await page.evaluate((name) => {
        const target = [...document.querySelectorAll('button')].find(
            (button) => button.offsetParent && (button.getAttribute('aria-label') == name || button.textContent.trim() == name)
        );
        target?.click();
        return !!target;
    }, label);
    assert(clicked, `No "${label}" button`);
};
const save = (label, extension) => {
    const file = downloaded(extension);
    return click(label).then(() => until(`${label} download`, file));
};
const text = () => page.evaluate(() => document.querySelector('.kvmb-ae-content')?.textContent ?? '');
const tables = () => page.evaluate(() => document.querySelectorAll('.kvmb-ae-content table').length);
const pdfPages = (pdf) => [...pdf.toString('latin1').matchAll(/\/Type\s*\/Page\b(?!s)/g)].length;
const shot = (name) => page.screenshot({ path: join(out, `${name}.png`) });
const step = (name) => console.log(`ok  ${name}`);

try {
    await page.goto('http://localhost:5199/#/playground', { waitUntil: 'load' });
    await until('the sample document', async () => (await text()).includes('Quarterly sales review'));
    await new Promise((wait) => setTimeout(wait, 1500));
    await shot('playground');
    assert.equal(await tables(), 1);
    step('editor opens the sample document');

    await page.click('.kvmb-ae-content h2');
    await page.keyboard.press('End');
    await page.keyboard.type(' typed here');
    await until('typing', async () => (await text()).includes('Summary typed here'));
    step('typing edits the document');

    const docx = await JSZip.loadAsync(await save('Export Word (.docx)', '.docx'));
    const xml = await docx.file('word/document.xml').async('string');
    const running = (await Promise.all(Object.keys(docx.files).filter((f) => /word\/(header|footer)\d+\.xml/.test(f)).map((f) => docx.file(f).async('string')))).join('');
    for (const part of ['Quarterly sales review', 'typed here', '<w:tbl>', '{{client_name}}']) assert(xml.includes(part), `document.xml lacks ${part}`);
    assert(running.includes('PAGE') && running.includes('NUMPAGES'), 'the footer has no page fields');
    step('Word export has the text, the table and live page fields');

    const pdf = await save('Export PDF', '.pdf');
    assert.equal(pdfPages(pdf), 1);
    step('PDF export goes through the export server');

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await save('Export Excel', '.xlsx'));
    assert.equal(workbook.worksheets[0].getCell('B2').value, 1240.5);
    step('Excel export writes the table with real numbers');

    const book = new ExcelJS.Workbook();
    book.addWorksheet('Costs').addRows([['Item', 'Cost'], ['Hosting', 120.5]]);
    const bookPath = join(out, 'costs.xlsx');
    await book.xlsx.writeFile(bookPath);
    await (await page.$('input[type=file][accept^=".xlsx"]')).uploadFile(bookPath);
    await until('the imported sheet', async () => (await tables()) == 2 && (await text()).includes('Hosting'));
    step('Excel import adds a table');

    const paragraphs = Array.from({ length: 90 }, (_, i) => `<p>Paragraph ${i + 1}. ${'The quick brown fox jumps over the lazy dog. '.repeat(3)}</p>`).join('');
    const { bytes } = await generateDocxFile({
        html: `<div class="page"><div class="header">Long report header</div><h1>Long report</h1><ol><li>First</li><li>Second</li></ol>${paragraphs}<table><tr><td>Last cell</td></tr></table></div>`,
        options: { pageSize: 'A4', orientation: 'portrait' },
    });
    const longPath = join(out, 'long.docx');
    writeFileSync(longPath, bytes);
    await click('Import Word (.docx)');
    const input = await until('the import dialog', () => page.$('.mantine-Modal-content input[type=file], .mantine-Modal-root input[type=file]'));
    await input.uploadFile(longPath);
    await new Promise((wait) => setTimeout(wait, 400));
    await shot('import-dialog');
    await page.evaluate(() => [...document.querySelectorAll('.mantine-Modal-root button')].filter((b) => /import|continue/i.test(b.textContent)).pop()?.click());
    await new Promise((wait) => setTimeout(wait, 600));
    await page.evaluate(() => [...document.querySelectorAll('.mantine-Modal-root button')].filter((b) => /^replace/i.test(b.textContent.trim())).pop()?.click());
    await until('the imported document', async () => (await text()).includes('Paragraph 90.'), 45_000);
    await new Promise((wait) => setTimeout(wait, 3000));
    await shot('imported');
    assert(!(await text()).includes('Quarterly sales review'), 'the old document is still there');
    step('Word import replaces the document');

    const shown = await page.evaluate(() => Number(/Page \d+ of (\d+)/i.exec(document.querySelector('.kvmb-ae-shell').innerText)?.[1]));
    const longPdf = await save('Export PDF', '.pdf');
    assert(shown > 2, `expected several pages, the status bar says ${shown}`);
    assert.equal(pdfPages(longPdf), shown);
    step(`a ${shown}-page document prints to ${shown} pages`);

    for (const id of ['start', 'word', 'pdf', 'excel', 'variables', 'server', 'api']) {
        await page.goto(`http://localhost:5199/#/${id}`);
        await until(`the ${id} page`, () => page.$('.docs-main h1'));
        await new Promise((wait) => setTimeout(wait, 200));
        await shot(`docs-${id}`);
    }
    await page.setViewport({ width: 390, height: 844 });
    await new Promise((wait) => setTimeout(wait, 300));
    const overflow = await page.evaluate(() => document.documentElement.scrollWidth - window.innerWidth);
    await shot('docs-mobile');
    assert(overflow <= 0, `the docs scroll sideways by ${overflow}px on a phone`);
    step('docs pages render');

    assert.deepEqual(problems, []);
    step('no errors in the console');
    console.log(`Files and screenshots: ${out}`);
} catch (error) {
    await shot('failure');
    console.error(error, problems, out);
    process.exitCode = 1;
} finally {
    exportServer.kill();
    await vite.close();
    await browser.close();
    await printing.close();
    gotenberg.close();
}
