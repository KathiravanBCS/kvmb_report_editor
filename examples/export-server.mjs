// The smallest export server: /api/export/pdf and /api/export/docx on port 8787, PDF through Gotenberg.
// Run `npm run build` first, and `docker compose up -d` for Gotenberg.
import { createServer } from 'node:http';
import { Readable } from 'node:stream';

import { createExportHandler } from '../dist/server.js';

const handle = createExportHandler({
    gotenberg: { url: process.env.GOTENBERG_URL ?? 'http://localhost:3000' },
    // Add `authorize: (request) => …` before you put this anywhere but your own machine.
});

const port = Number(process.env.PORT ?? 8787);

createServer(async (incoming, outgoing) => {
    const hasBody = incoming.method != 'GET' && incoming.method != 'HEAD';
    const response = await handle(
        new Request(new URL(incoming.url ?? '/', `http://localhost:${port}`), {
            method: incoming.method,
            headers: Object.entries(incoming.headers).map(([name, value]) => [name, String(value)]),
            ...(hasBody ? { body: Readable.toWeb(incoming), duplex: 'half' } : {}),
        })
    );

    outgoing.writeHead(response.status, Object.fromEntries(response.headers));
    outgoing.end(Buffer.from(await response.arrayBuffer()));
}).listen(port, '127.0.0.1', () => console.log(`Export server on http://localhost:${port}/api/export/{pdf,docx}`));
