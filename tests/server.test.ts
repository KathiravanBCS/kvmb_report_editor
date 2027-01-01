import { createServer } from 'node:http';
import type { AddressInfo } from 'node:net';
import JSZip from 'jszip';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';

import { createExportHandler, generateDocxFile, sanitizeEditorHtml } from '../src/adapters/server';

const PNG =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const PAGE = { pageWidthPx: 768, pageHeightPx: 960, landscape: false };

const unzip = async (bytes: Uint8Array) => {
    const zip = await JSZip.loadAsync(bytes);
    return { zip, xml: await zip.file('word/document.xml')!.async('string') };
};

describe('generateDocxFile', () => {
    it('writes headings, tables, lists and pictures as Word content', async () => {
        const { bytes } = await generateDocxFile({
            html: `<div class="page"><h1>Title</h1><ul><li>Point</li></ul><table><tr><td>Cell</td></tr></table><img src="${PNG}" width="40" height="40"></div>`,
            options: { pageSize: 'A4', orientation: 'portrait' },
        });
        const { zip, xml } = await unzip(bytes);

        expect(xml).toContain('Title');
        expect(xml).toContain('<w:tbl>');
        expect(xml).toContain('<w:drawing>');
        expect(xml).toMatch(/<w:pgSz[^>]*w:w="11906"[^>]*w:h="16838"/);
        expect(Object.keys(zip.files).some((name) => /^word\/media\/.+\.png$/.test(name))).toBe(true);
    });

    it('applies class styles and removes active content', async () => {
        const { bytes, warnings } = await generateDocxFile({
            html: '<style>.red{color:#ff0000}</style><p class="red" onclick="x()">Red</p><script>bad()</script><a href="javascript:x()">link</a>',
        });
        const { xml } = await unzip(bytes);

        expect(xml).toContain('FF0000');
        expect(xml).not.toContain('bad()');
        expect(xml).not.toContain('color:#ff0000');
        expect(warnings.map((warning) => warning.type).sort()).toEqual(['BLOCKED_URL', 'REMOVED_ATTRIBUTE', 'REMOVED_ELEMENT']);
    });

    it('does not fetch pictures from private addresses', async () => {
        let asked = 0;
        const server = createServer((_, response) => {
            asked++;
            response.end();
        }).listen(0, '127.0.0.1');
        await new Promise((resolve) => server.once('listening', resolve));
        const { port } = server.address() as AddressInfo;

        await generateDocxFile({ html: `<p>Text</p><img src="http://127.0.0.1:${port}/a.png"><img src="http://[::ffff:7f00:1]:${port}/a.png">` });
        server.close();

        expect(asked).toBe(0);
    });

    it('keeps a placeholder in one run despite its wrap hints', async () => {
        const { bytes } = await generateDocxFile({ html: '<p>For {{client_<wbr>short_<wbr>name}}</p>' });

        expect((await unzip(bytes)).xml).toContain('{{client_short_name}}');
    });

    it('refuses an empty document', async () => {
        await expect(generateDocxFile({ html: '  ' })).rejects.toThrow(/no content/);
    });
});

it('sanitizeEditorHtml drops what a renderer would fetch or run', () => {
    const { html } = sanitizeEditorHtml(
        '<style>@import "https://x.test/a.css";p{background:u\\72 l(https://x.test/b)}</style><p onclick="a()">Keep</p><img src="https://x.test/c.png"><img src="data:image/png;base64,AA"><iframe src="file:///etc/passwd"></iframe><a href="https://ok.test">link</a>'
    );

    expect(html).not.toContain('x.test');
    expect(html).not.toMatch(/onclick|iframe/);
    expect(html).toContain('data:image/png;base64,AA');
    expect(html).toContain('https://ok.test');
});

describe('createExportHandler', () => {
    const received: { url?: string; body: string }[] = [];
    let status = 200;
    const gotenberg = createServer((request, response) => {
        const chunks: Buffer[] = [];
        request.on('data', (chunk) => chunks.push(chunk));
        request.on('end', () => {
            received.push({ url: request.url, body: Buffer.concat(chunks).toString() });
            response.statusCode = status;
            response.end(status == 200 ? '%PDF-1.7' : 'Chromium crashed');
        });
    });
    let handler: ReturnType<typeof createExportHandler>;

    beforeAll(async () => {
        await new Promise<void>((resolve) => gotenberg.listen(0, '127.0.0.1', resolve));
        handler = createExportHandler({
            gotenberg: { url: `http://127.0.0.1:${(gotenberg.address() as AddressInfo).port}/` },
            maxBodyBytes: 2000,
            authorize: (request) => request.headers.get('x-key') == 'ok',
        });
    });
    afterAll(() => gotenberg.close());

    const post = (kind: string, body: unknown, key = 'ok') =>
        handler(
            new Request(`http://app.test/api/export/${kind}`, {
                method: 'POST',
                headers: { 'x-key': key },
                body: typeof body == 'string' ? body : JSON.stringify(body),
            })
        );

    it('sends clean HTML and the page size to Gotenberg', async () => {
        const response = await post('pdf', { html: '<p>Hi</p><script>bad()</script>', page: PAGE });
        const sent = received.at(-1)!;

        expect(response.status).toBe(200);
        expect(response.headers.get('content-type')).toBe('application/pdf');
        expect(await response.text()).toBe('%PDF-1.7');
        expect(sent.url).toBe('/forms/chromium/convert/html');
        expect(sent.body).toContain('filename="index.html"');
        expect(sent.body).toMatch(/name="paperWidth"\s+8\.0000/);
        expect(sent.body).toMatch(/name="paperHeight"\s+10\.0000/);
        expect(sent.body).not.toContain('bad()');
    });

    it('builds Word files', async () => {
        const response = await post('docx', { html: '<p>Hello</p>' });
        expect((await unzip(new Uint8Array(await response.arrayBuffer()))).xml).toContain('Hello');
    });

    it('reports a Gotenberg failure', async () => {
        status = 503;
        const response = await post('pdf', { html: '<p>Hi</p>', page: PAGE });
        status = 200;

        expect(response.status).toBe(502);
        expect(await response.json()).toEqual({ error: expect.stringContaining('HTTP 503') });
    });

    it.each([
        ['an unauthorised caller', () => post('pdf', { html: 'x' }, 'no'), 401],
        ['an unknown export', () => post('exe', { html: 'x' }), 404],
        ['broken JSON', () => post('pdf', '{'), 400],
        ['a JSON null', () => post('pdf', 'null'), 400],
        ['a missing page size', () => post('pdf', { html: '<p>x</p>' }), 400],
        ['a body over the limit', () => post('docx', { html: 'x'.repeat(3000) }), 413],
    ])('refuses %s', async (_, send, expected) => {
        expect((await send()).status).toBe(expected);
    });
});
