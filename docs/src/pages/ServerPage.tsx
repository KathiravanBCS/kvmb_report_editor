import { Alert, Code, Text } from '@mantine/core';

import { PageTitle, PropsTable, Section, Snippet } from '../ui';

export const ServerPage = () => (
    <>
        <PageTitle title="Server helpers">
            Optional. Use them for PDF files through Gotenberg, or to build Word files in a job.
        </PageTitle>

        <Section title="Install the extras">
            <Snippet language="bash" code="npm install jsdom undici" />
            <Text>
                Node 20 or later. Import from <Code>kvmb-report-editor/server</Code>; it never reaches your browser bundle.
            </Text>
        </Section>

        <Section title="One route for both exports">
            <Text>
                <Code>createExportHandler</Code> takes a web-standard <Code>Request</Code> and returns a <Code>Response</Code>, so
                it fits Next.js, Hono, Bun and others. The last part of the path picks the format.
            </Text>
            <Snippet
                code={`
// app/api/export/[kind]/route.ts (Next.js)
import { createExportHandler } from 'kvmb-report-editor/server';

export const POST = createExportHandler({
  gotenberg: { url: process.env.GOTENBERG_URL! },
  authorize: (request) => isSignedIn(request),
});`}
            />
            <Alert color="yellow" title="Add your own access check" my="md">
                The handler has none until you pass <Code>authorize</Code>.
            </Alert>
            <PropsTable
                head="Option"
                rows={[
                    ['gotenberg', '{ url, headers?, timeoutMs? }', 'Where Gotenberg runs. Waits 60 seconds by default.'],
                    ['authorize', '(request) => boolean', 'Return false to answer 401.'],
                    ['maxBodyBytes', 'number', 'Largest request accepted. 50 MB by default.'],
                ]}
            />
        </Section>

        <Section title="Files from a job">
            <Snippet
                code={`
import { convertOfficeToPdf, generateDocxFile, renderPdfFile } from 'kvmb-report-editor/server';

const { bytes, warnings } = await generateDocxFile({ html, options: { pageSize: 'A4' } });

const pdf = await renderPdfFile(
  { html, page: { pageWidthPx: 794, pageHeightPx: 1123, landscape: false } },
  { url: 'http://localhost:3000' },
);

// Word or Excel to PDF through LibreOffice
const converted = await convertOfficeToPdf(new Blob([bytes]), 'report.docx', { url: 'http://localhost:3000' });`}
            />
        </Section>

        <Section title="What is checked">
            <Text>
                Before a document reaches Gotenberg, scripts, frames, event handlers and remote references are removed. For Word
                files, pictures on private network addresses are refused, and downloads are limited in size, time and number.
            </Text>
        </Section>
    </>
);
