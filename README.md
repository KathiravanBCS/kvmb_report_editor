# kvmb-report-editor

A Word-style report editor for React. It shows real pages with headers, footers and footnotes, opens and saves
`.docx` files, prints to PDF, and trades tables with Excel.

Built on [RoosterJS](https://github.com/microsoft/roosterjs), [Mantine](https://mantine.dev),
[docx](https://github.com/dolanmiu/docx), [Gotenberg](https://gotenberg.dev) and
[ExcelJS](https://github.com/exceljs/exceljs).

| Feature | Runs in | Needs a server |
| --- | --- | --- |
| Editing with live pagination | Browser | No |
| Word import and export | Browser (export also in Node) | No |
| Excel import and export | Browser | No |
| PDF through the print dialog | Browser | No |
| PDF as a downloaded file | Gotenberg | Yes |

## Install

You need React 19 and Mantine 8. The package is not on the npm registry yet, so pack a clone:

```bash
git clone https://github.com/KathiravanBCS/kvmb_report_editor.git
cd kvmb_report_editor
npm install && npm pack
```

Then, in your app:

```bash
npm install ../kvmb_report_editor/kvmb-report-editor-0.1.0.tgz
npm install react react-dom @mantine/core@8 @mantine/hooks@8 @mantine/modals@8 @mantine/notifications@8
```

## Use

```tsx
import '@mantine/core/styles.css';
import '@mantine/notifications/styles.css';
import 'kvmb-report-editor/styles.css';
import { useRef } from 'react';
import { ReportEditor, ReportEditorProvider, createServerRenderer } from 'kvmb-report-editor';
import type { ReportEditorHandle } from 'kvmb-report-editor';

const renderPdf = createServerRenderer('/api/export/pdf');

export function App() {
    const editor = useRef<ReportEditorHandle>(null);

    return (
        <ReportEditorProvider>
            <button onClick={() => console.log(editor.current?.getDocument())}>Save</button>
            <div style={{ height: '90vh', display: 'flex', flexDirection: 'column' }}>
                <ReportEditor
                    ref={editor}
                    documentName="Quarterly review"
                    initialDocument={{ html: '<h1>Quarterly review</h1>' }}
                    renderPdf={renderPdf}
                />
            </div>
        </ReportEditorProvider>
    );
}
```

- `getDocument()` returns plain JSON. Store it and pass it back as `initialDocument`.
- Leave `renderPdf` out and Export PDF opens the browser's print dialog.
- If your app already has `MantineProvider`, `ModalsProvider` and `Notifications`, skip `ReportEditorProvider`.

### Without the editor

```ts
import { convertDocxToHtml, generateDocx } from 'kvmb-report-editor/word';
import { exportRowsToExcel, exportTablesToExcel, importExcel } from 'kvmb-report-editor/excel';

const { html } = await convertDocxToHtml(file);
const docx = await generateDocx({ html, options: { pageSize: 'A4' } });
const sheets = await importExcel(workbook);
const xlsx = await exportTablesToExcel(html);
```

## PDF with Gotenberg

Keep Gotenberg on a private network and put your own route in front of it. In your server, install the two optional
peers with `npm install jsdom undici`, then:

```ts
import { createExportHandler } from 'kvmb-report-editor/server';

export const POST = createExportHandler({
    gotenberg: { url: process.env.GOTENBERG_URL! },
    authorize: (request) => isSignedIn(request),
});
```

The handler takes a web-standard `Request`. The last part of the path, `pdf` or `docx`, picks the format. It has no
access control until you pass `authorize`. For plain Node, see
[`examples/export-server.mjs`](examples/export-server.mjs).

## Docs and development

The docs site is a Mantine app with a live playground.

```bash
npm install
npm run dev              # docs on http://localhost:5174
npm run build            # the package, into dist/
npm run docs:build       # the docs site, into docs/dist/
npm run typecheck
npm test                 # unit tests
npm run test:e2e         # the whole chain in Chrome; run the build first
```

To try PDF files from Gotenberg in the playground:

```bash
docker compose up -d     # Gotenberg on localhost:3000
npm run build
npm run export-server    # /api/export/pdf on localhost:8787
VITE_PDF_URL=/api/export/pdf npm run dev
```

In PowerShell, set the variable first: `$env:VITE_PDF_URL = '/api/export/pdf'`.

The layout follows the KVMB Data Table package. [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) has the details.

| Folder | Contents |
| --- | --- |
| `src/core` | `ReportEditor`, `AdvancedEditor`, the provider, the document model, editor types and constants |
| `src/components` | Mantine UI: ribbon, dialogs, panels, canvas layers, status bar, pictograms |
| `src/features` | Editing logic without UI: pagination, numbering, tables, variables, Word import rules and more |
| `src/export` | `word`, `pdf`, `excel` entry points, and the document export contract |
| `src/adapters` | `server`: Node helpers and the export route |
| `src/hooks`, `src/utils` | Shared React hooks and small helpers |
| `src/styles` | The editor stylesheet, shipped as `styles.css` |
| `examples` | Sample data, the live demos used by the docs, and the export server |
| `docs` | Docs site and playground |

## Limits

- Word import uses one page setup for the whole document; sections with other settings become page breaks.
- Multi-column text is imported as one column. Accept or reject tracked changes in Word before importing.
- `npm audit` reports `unzipper` and `uuid` through ExcelJS. This package does not use the ExcelJS stream reader, the part
  that loads `unzipper`.
- Fonts are not bundled. Use `registerFonts()` with files you are licensed to embed, so that a PDF matches the screen.

## Licence

No licence has been granted yet (`UNLICENSED`).
