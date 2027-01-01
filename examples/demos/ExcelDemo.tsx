import { useState } from 'react';
import { Button, FileButton, Group, Stack, Text } from '@mantine/core';
import { saveAs } from 'file-saver';
import { exportRowsToExcel, exportTablesToExcel, importExcel } from 'kvmb-report-editor/excel';
import type { ExcelSheetHtml } from 'kvmb-report-editor/excel';

import { SAMPLE_DOCUMENT } from '../data';

const ORDERS = [
    { item: 'Notebook', quantity: 12, price: 4.5 },
    { item: 'Desk lamp', quantity: 3, price: 38 },
];

export function ExcelDemo() {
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
        <Stack gap="sm">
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
                <Text size="sm" role="status">
                    {status}
                </Text>
            )}
            {sheets.map((sheet) => (
                <div key={sheet.name}>
                    <Text fw={600} size="sm" mb={4}>
                        {sheet.name}
                    </Text>
                    {/* importExcel escapes every value it writes. */}
                    <div className="docs-sheet-preview" dangerouslySetInnerHTML={{ __html: sheet.html }} />
                </div>
            ))}
        </Stack>
    );
}
