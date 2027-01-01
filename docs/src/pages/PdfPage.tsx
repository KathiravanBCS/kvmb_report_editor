import { Code, Text } from '@mantine/core';

import { Callout, CodeBlock, Page, Section } from '../components/Doc';

export function PdfPage() {
    return (
        <Page title="PDF and Gotenberg" intro="The editor hands over finished pages, so the PDF breaks where the screen does.">
            <Section title="Without a server">
                <Text>
                    Leave <Code>renderPdf</Code> out and Export PDF opens the browser’s print dialog, where the user picks “Save as PDF”.
                    Nothing to set up.
                </Text>
            </Section>

            <Section title="With Gotenberg">
                <Text>
                    Gotenberg is a headless Chromium in a container. Start it with the compose file in this repository, then put the export
                    handler in front of it:
                </Text>
                <CodeBlock
                    language="bash"
                    code={`
docker compose up -d     # Gotenberg on localhost:3000
npm run build
npm run export-server    # /api/export/pdf on localhost:8787`}
                />
                <CodeBlock
                    code={`
import { ReportEditor, createServerRenderer } from 'kvmb-report-editor';

const renderPdf = createServerRenderer('/api/export/pdf', {
  headers: async () => ({ authorization: \`Bearer \${await getToken()}\` }),
});

<ReportEditor renderPdf={renderPdf} documentName="Quarterly review" />`}
                />
                <Callout title="Keep Gotenberg private" tone="warning">
                    Gotenberg opens whatever HTML it is given and has no login by default. Keep it on a private network and let only your
                    own server talk to it.
                </Callout>
            </Section>

            <Section title="Any other renderer">
                <Text>
                    <Code>renderPdf</Code> is a function from a document to a Blob, so any service that prints HTML will do.
                </Text>
                <CodeBlock
                    code={`
<ReportEditor
  renderPdf={async ({ html, page, fileName }) => {
    // page.pageWidthPx and page.pageHeightPx are CSS pixels, orientation applied
    return myPrintService(html, page);
  }}
/>`}
                />
            </Section>

            <Section title="Fonts">
                <Text>
                    A PDF only matches the screen when the renderer has the same fonts. Register the files you are licensed to embed and
                    they travel inside the document:
                </Text>
                <CodeBlock
                    code={`
import { registerFonts } from 'kvmb-report-editor';

registerFonts({ 'Brand Sans': '/fonts/brand-sans.ttf' });`}
                />
            </Section>
        </Page>
    );
}
