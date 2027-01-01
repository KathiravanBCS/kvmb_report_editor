import { useState } from 'react';
import { Button, Code, FileButton, Group, Text } from '@mantine/core';
import { saveAs } from 'file-saver';
import { exportRowsToExcel, exportTablesToExcel, importExcel } from 'kvmb-report-editor';
import type { ExcelSheetHtml } from 'kvmb-report-editor';

import { SAMPLE_DOCUMENT } from '../sample';
import { Demo, PageTitle, Section, Snippet } from '../ui';

const ORDERS = [
    { item: 'Notebook', quantity: 12, price: 4.5 },
    { item: 'Desk lamp', quantity: 3, price: 38 },
];

const ExcelDemo = () => {
    const [sheets, setSheets] = useState<ExcelSheetHtml[]>([]);
    const [status, setStatus] = useState('');

    const read = async (file: File | null) => {
        if (!file) return;

        try {
            const found = await importExcel(file, { maxRows: 50 });
            setSheets(found);
            setStatus(found.length ? `Read ${found.length} sheet(s) from ${file.name}.` : `${file.name} has no content.`);
        } catch (error) {
            setSheets([]);
            setStatus(error instanceof Error ? error.message : 'The file could not be read.');
        }
    };

    const saveTables = async () => {
        const blob = await exportTablesToExcel(SAMPLE_DOCUMENT.html, { sheetNames: ['Sales'] });
        if (blob) saveAs(blob, 'sales.xlsx');
    };

    const saveRows = async () =>
        saveAs(
            await exportRowsToExcel(ORDERS, [
                { header: 'Item', value: 'item' },
                { header: 'Quantity', value: 'quantity' },
                { header: 'Total', value: (order) => order.quantity * order.price, numberFormat: '#,##0.00' },
            ]),
            'orders.xlsx'
        );

    return (
        <Demo>
            <Group>
                <Button onClick={saveTables}>Export the sample’s table</Button>
                <Button variant="default" onClick={saveRows}>
                    Export plain rows
                </Button>
                <FileButton onChange={read} accept=".xlsx">
                    {(props) => (
                        <Button variant="default" {...props}>
                            Preview an .xlsx file
                        </Button>
                    )}
                </FileButton>
            </Group>
            {status && (
                <Text size="sm" mt="sm" role="status">
                    {status}
                </Text>
            )}
            {sheets.map((sheet) => (
                <div key={sheet.name}>
                    <Text fw={600} size="sm" mt="md" mb={4}>
                        {sheet.name}
                    </Text>
                    {/* importExcel escapes every value it writes. */}
                    <div className="docs-sheet-preview" dangerouslySetInnerHTML={{ __html: sheet.html }} />
                </div>
            ))}
        </Demo>
    );
};

export const ExcelPage = () => (
    <>
        <PageTitle title="Excel tables">
            Bring sheets in as tables, and send a report’s tables out as a workbook. Built on ExcelJS.
        </PageTitle>

        <ExcelDemo />

        <Section title="In the editor">
            <Text>
                Import Excel adds each visible sheet at the caret as a table, with merged cells, widths, colours, borders and
                number formats. Export Excel puts every table in the document on a sheet of its own.
            </Text>
            <Snippet
                code={`
await editor.current.importExcel(file, { sheets: ['Budget'], maxRows: 200 });
await editor.current.exportExcel({ sheetNames: ['Sales', 'Costs'] });`}
            />
        </Section>

        <Section title="Without the editor">
            <Snippet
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
                On export, <Code>1,250.50</Code> and <Code>12%</Code> become numbers Excel can add up. Codes with a leading zero
                stay text, and so does anything starting with <Code>=</Code>: a formula is never written from document text. Set{' '}
                <Code>detectNumbers: false</Code> to keep everything as text.
            </Text>
            <Text mt="sm">
                On import, a formula shows its last saved result. Theme colours, charts and pictures are left out, and a sheet is
                cut at 1,000 rows and 50 columns unless you ask for more.
            </Text>
        </Section>
    </>
);
