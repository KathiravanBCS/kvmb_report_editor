import { Button, Code, Group, List, Text } from '@mantine/core';

import { PageTitle, Section, Snippet } from '../ui';

export const GettingStarted = () => (
    <>
        <PageTitle title="Write reports that stay paginated">
            A React report editor with real pages, headers, footers and footnotes. It opens and saves Word files, prints to
            PDF, and trades tables with Excel.
        </PageTitle>

        <Group mt="lg">
            <Button component="a" href="#/playground">
                Open the playground
            </Button>
            <Button component="a" href="#/api" variant="default">
                API reference
            </Button>
        </Group>

        <Section title="Install">
            <Snippet
                language="bash"
                code={`npm install kvmb-report-editor
npm install react react-dom @mantine/core@8 @mantine/hooks@8 @mantine/modals@8 @mantine/notifications@8`}
            />
            <Text>
                The package is not on the npm registry yet. Until it is, pack a clone and install the file:
            </Text>
            <Snippet
                language="bash"
                code={`# in a clone of this repository
npm install && npm pack

# in your app
npm install ../kvmb_report_editor/kvmb-report-editor-0.1.0.tgz`}
            />
        </Section>

        <Section title="Show an editor">
            <Snippet
                code={`
import '@mantine/core/styles.css';
import '@mantine/notifications/styles.css';
import 'kvmb-report-editor/styles.css';
import { ReportEditor, ReportEditorProvider } from 'kvmb-report-editor';

export function App() {
  return (
    <ReportEditorProvider>
      <div style={{ height: '100vh', display: 'flex', flexDirection: 'column' }}>
        <ReportEditor
          documentName="Quarterly review"
          initialDocument={{ html: '<h1>Quarterly review</h1>' }}
        />
      </div>
    </ReportEditorProvider>
  );
}`}
            />
            <Text>
                Already using Mantine? Skip <Code>ReportEditorProvider</Code>. Your own <Code>MantineProvider</Code> needs{' '}
                <Code>ModalsProvider</Code> and <Code>Notifications</Code> inside it, because the editor opens dialogs and
                shows messages through them.
            </Text>
        </Section>

        <Section title="Save and reopen">
            <Text>
                <Code>getDocument()</Code> returns plain JSON: the body, page setup, headers and footers, page design and text
                boxes. Store it as it is and pass it back as <Code>initialDocument</Code>.
            </Text>
            <Snippet
                code={`
const editor = useRef<ReportEditorHandle>(null);

const save = () =>
  fetch('/reports/42', {
    method: 'PUT',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(editor.current!.getDocument()),
  });

<ReportEditor ref={editor} initialDocument={report} />`}
            />
        </Section>

        <Section title="What is inside">
            <List spacing="xs">
                <List.Item>RoosterJS for the editing surface, and Mantine for the ribbon, panels and dialogs.</List.Item>
                <List.Item>docx and docx-preview for Word files, both running in the browser.</List.Item>
                <List.Item>Gotenberg for PDF files, with the browser’s print dialog when you have no server.</List.Item>
                <List.Item>ExcelJS for spreadsheets, loaded the first time someone needs it.</List.Item>
            </List>
        </Section>
    </>
);
