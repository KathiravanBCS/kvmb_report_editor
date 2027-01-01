import { useState } from 'react';
import { Button, Code, FileButton, Group, Text } from '@mantine/core';
import { saveAs } from 'file-saver';
import { convertDocxToHtml, generateDocx } from 'kvmb-report-editor';

import { Demo, PageTitle, Section, Snippet } from '../ui';

const WordDemo = () => {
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
        <Demo>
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
                <Text size="sm" mt="sm" role="status">
                    {status}
                </Text>
            )}
            {html && (
                <Code block mt="sm" mah={240} style={{ overflow: 'auto' }}>
                    {html.slice(0, 4000)}
                </Code>
            )}
        </Demo>
    );
};

export const WordPage = () => (
    <>
        <PageTitle title="Word import and export">
            Both directions run in the browser. Documents never leave the user’s machine unless you send them.
        </PageTitle>

        <WordDemo />

        <Section title="In the editor">
            <Text>
                The ribbon has Import Word and Export Word. Import brings in styles, numbering, tables, pictures, headers and
                footers, footnotes, comments, watermarks and page setup. Export writes real Word features: numbering, page
                fields, footnotes, page borders and sections.
            </Text>
            <Snippet
                code={`
// Replace the whole document, or insert at the caret
await editor.current.importWord(file, 'replace');

// Download through the ribbon's own path
await editor.current.exportWord();

// Get the file without downloading it
const result = await editor.current.exportWord({ silent: true });
await upload(result.blob, result.fileName);`}
            />
        </Section>

        <Section title="Without the editor">
            <Snippet
                code={`
import { convertDocxToHtml, generateDocx } from 'kvmb-report-editor/word';

const { html, warnings } = await convertDocxToHtml(file);

const blob = await generateDocx({
  html: '<div class="page"><h1>Invoice</h1></div>',
  css: ['h1 { color: #0b6b5d }'],
  options: { pageSize: 'A4', orientation: 'portrait', marginPreset: 'normal' },
});`}
            />
            <Text>
                Each <Code>div.page</Code> becomes a Word section that starts on a new page. Styles are resolved from inline
                CSS, <Code>style</Code> tags and the <Code>css</Code> you pass.
            </Text>
        </Section>

        <Section title="Good to know">
            <Text>
                Only .docx files can be read, not the older .doc. A remote picture is included only if its server allows your
                site to read it (CORS). Word repaginates with its own font metrics, so a page can break a line earlier or later
                than on screen.
            </Text>
        </Section>
    </>
);
