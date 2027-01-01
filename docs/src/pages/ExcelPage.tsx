import { Code, Text } from '@mantine/core';

import { ExcelDemo } from '../../../examples/demos/ExcelDemo';
import excelDemoCode from '../../../examples/demos/ExcelDemo.tsx?raw';
import { CodeBlock, Demo, Page, Section } from '../components/Doc';

export function ExcelPage() {
    return (
        <Page title="Excel tables" intro="Bring sheets in as tables, and send a report’s tables out as a workbook. Built on ExcelJS.">
            <Section title="Try it">
                <Demo
                    component={ExcelDemo}
                    code={excelDemoCode}
                    fileName="ExcelDemo.tsx"
                    title="Workbooks in the browser"
                    description="Export tables or rows, or preview a sheet"
                />
            </Section>

            <Section title="In the editor">
                <Text>
                    Import Excel adds each visible sheet at the caret as a table, with merged cells, widths, colours, borders and number
                    formats. Export Excel puts every table in the document on a sheet of its own.
                </Text>
                <CodeBlock
                    code={`
await editor.current.importExcel(file, { sheets: ['Budget'], maxRows: 200 });
await editor.current.exportExcel({ sheetNames: ['Sales', 'Costs'] });`}
                />
            </Section>

            <Section title="Without the editor">
                <CodeBlock
                    code={`
import { exportRowsToExcel, exportTablesToExcel, importExcel } from 'kvmb-report-editor/excel';

const sheets = await importExcel(file);          // [{ name, html, rows, columns, truncated }]
const tables = await exportTablesToExcel(html);  // Blob, or null without tables
const list = await exportRowsToExcel(orders, [
  { header: 'Item', value: 'item' },
  { header: 'Total', value: (o) => o.quantity * o.price, numberFormat: '#,##0.00' },
]);`}
                />
            </Section>

            <Section title="How values are treated">
                <Text>
                    On export, <Code>1,250.50</Code> and <Code>12%</Code> become numbers Excel can add up. Codes with a leading zero stay
                    text, and so does anything starting with <Code>=</Code>: a formula is never written from document text. Set{' '}
                    <Code>detectNumbers: false</Code> to keep everything as text.
                </Text>
                <Text>
                    On import, a formula shows its last saved result. Theme colours, charts and pictures are left out, and a sheet is cut at
                    1,000 rows and 50 columns unless you ask for more.
                </Text>
            </Section>
        </Page>
    );
}
