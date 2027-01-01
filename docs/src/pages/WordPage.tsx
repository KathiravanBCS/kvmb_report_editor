import { Code, Text } from '@mantine/core';

import { WordDemo } from '../../../examples/demos/WordDemo';
import wordDemoCode from '../../../examples/demos/WordDemo.tsx?raw';
import { CodeBlock, Demo, Page, Section } from '../components/Doc';

export function WordPage() {
    return (
        <Page
            title="Word import and export"
            intro="Both directions run in the browser. Documents never leave the user’s machine unless you send them."
        >
            <Section title="Try it">
                <Demo
                    component={WordDemo}
                    code={wordDemoCode}
                    fileName="WordDemo.tsx"
                    title="Word files in the browser"
                    description="Build a .docx, or read one into HTML"
                />
            </Section>

            <Section title="In the editor">
                <Text>
                    The ribbon has Import Word and Export Word. Import brings in styles, numbering, tables, pictures, headers and footers,
                    footnotes, comments, watermarks and page setup. Export writes real Word features: numbering, page fields, footnotes,
                    page borders and sections.
                </Text>
                <CodeBlock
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
                <CodeBlock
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
                    Each <Code>div.page</Code> becomes a Word section that starts on a new page. Styles are resolved from inline CSS,{' '}
                    <Code>style</Code> tags and the <Code>css</Code> you pass.
                </Text>
            </Section>

            <Section title="Good to know">
                <Text>
                    Only .docx files can be read, not the older .doc. A remote picture is included only if its server allows your site to
                    read it (CORS). Word repaginates with its own font metrics, so a page can break a line earlier or later than on screen.
                </Text>
            </Section>
        </Page>
    );
}
