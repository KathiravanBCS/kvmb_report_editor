import { useState } from 'react';
import { Button, Code, FileButton, Group, Stack, Text } from '@mantine/core';
import { saveAs } from 'file-saver';
import { convertDocxToHtml, generateDocx } from 'kvmb-report-editor/word';

export function WordDemo() {
    const [status, setStatus] = useState('');
    const [html, setHtml] = useState('');

    const download = async () => {
        const blob = await generateDocx({
            html: '<h1>Hello from the browser</h1><p>This file was built <strong>without a server</strong>.</p>',
            options: { pageSize: 'A4', orientation: 'portrait' },
        });
        saveAs(blob, 'hello.docx');
        setStatus(`Saved hello.docx (${Math.round(blob.size / 1024)} KB).`);
    };

    const read = async (file: File | null) => {
        if (!file) return;

        try {
            const result = await convertDocxToHtml(file);
            setHtml(result.html);
            setStatus(`Read ${file.name}: ${result.html.length.toLocaleString()} characters of HTML.`);
        } catch (error) {
            setHtml('');
            setStatus(error instanceof Error ? error.message : 'The file could not be read.');
        }
    };

    return (
        <Stack gap="sm">
            <Group>
                <Button onClick={download}>Download hello.docx</Button>
                <FileButton onChange={read} accept=".docx">
                    {(props) => (
                        <Button variant="default" {...props}>
                            Read a .docx file
                        </Button>
                    )}
                </FileButton>
            </Group>
            {status && (
                <Text size="sm" role="status">
                    {status}
                </Text>
            )}
            {html && (
                <Code block className="docs-demo-output">
                    {html.slice(0, 4000)}
                </Code>
            )}
        </Stack>
    );
}
