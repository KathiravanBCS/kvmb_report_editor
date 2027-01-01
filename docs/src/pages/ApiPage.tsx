import { Code, Text } from '@mantine/core';

import { CodeBlock, Page, PropsTable, Section } from '../components/Doc';
import type { PropRow } from '../components/Doc';

const rows = (list: [name: string, type: string, description: string, category?: string][]): PropRow[] =>
    list.map(([name, type, description, category]) => ({ name, type, description, category }));

export function ApiPage() {
    return (
        <Page title="API reference" intro="Everything ships with TypeScript types; these are the parts you will use most.">
            <Section title="ReportEditor">
                <PropsTable
                    rows={rows([
                        [
                            'initialDocument',
                            'ReportDocument',
                            'The document to open. Read once: change the key to load another.',
                            'Document',
                        ],
                        ['documentName', 'string', 'The name downloads are saved under.', 'Document'],
                        ['onChange', '(html: string) => void', 'Called with the body’s HTML shortly after an edit.', 'Document'],
                        ['renderPdf', 'RenderPdf', 'Makes the PDF. Without it, the print dialog opens.', 'Files'],
                        ['generateDocx', 'GenerateDocx', 'Builds Word files somewhere else, such as your server.', 'Files'],
                        ['onExported', '({ blob, fileName }) => void', 'Called with each file the user exports.', 'Files'],
                        ['onBeforeExportWord', '() => boolean | Promise<boolean>', 'Return false to stop a Word export.', 'Files'],
                        ['variablesSource', 'VariablesSource', 'Turns on template variables.', 'Document'],
                        ['author', '{ name, email }', 'Who new comments are signed by.', 'Document'],
                        [
                            'readOnly',
                            'boolean',
                            'Locks headers, footers and the ribbon’s editing controls. The body stays editable; lock it with a plugin.',
                            'Ribbon',
                        ],
                        [
                            'hiddenFeatures',
                            "('importWord' | 'exportWord' | 'exportPdf' | 'importExcel' | 'exportExcel')[]",
                            'File buttons to leave out.',
                            'Ribbon',
                        ],
                        ['hiddenRibbonTabs', 'RibbonTabId[]', 'Ribbon tabs to leave out.', 'Ribbon'],
                        ['hiddenRibbonKeys', 'string[]', 'Single ribbon controls to leave out, such as htmlSource.', 'Ribbon'],
                        ['extraTrailingItems', 'RibbonItem[]', 'Your own ribbon buttons and menus.', 'Ribbon'],
                        ['extensions', '{ plugins?, domToModel?, modelToDom? }', 'RoosterJS plugins and model handlers.', 'Layout'],
                        ['sidePanel', 'ReactNode', 'A panel beside the page.', 'Layout'],
                        ['initialZoom', 'number', 'From 0.25 to 3. Defaults to 1.', 'Layout'],
                        ['orientation', "'portrait' | 'landscape'", 'Page orientation when the document does not set one.', 'Layout'],
                    ])}
                />
            </Section>

            <Section title="ReportEditorHandle">
                <PropsTable
                    head="Method"
                    rows={rows([
                        ['getDocument()', 'ReportDocument', 'The whole document as JSON.'],
                        ['getHtml(), setHtml(html)', 'string', 'The body only.'],
                        ['exportWord(options?)', 'Promise<{ blob, fileName } | null>', 'Use silent: true to skip the download.'],
                        [
                            'exportPdf(options?)',
                            'Promise<{ blob, fileName } | null>',
                            'Use download: false to keep the file to yourself. Null when it printed.',
                        ],
                        ['exportExcel(options?)', 'Promise<{ blob, fileName } | null>', 'Null when there are no tables.'],
                        ['importWord(file, mode?)', 'Promise<void>', 'Mode is replace (default) or insert.'],
                        ['importExcel(file, options?)', 'Promise<void>', 'Adds tables at the caret.'],
                        ['getPageLayout()', '{ pageCount, pages }', 'The pages as laid out now.'],
                        ['waitForLayout()', 'Promise<void>', 'Resolves when the page count has settled.'],
                        ['hasPendingChange()', 'boolean', 'True between an edit and its onChange call.'],
                        ['getEditor()', 'IEditor | null', 'The RoosterJS editor, for anything not covered here.'],
                    ])}
                />
            </Section>

            <Section title="ReportDocument">
                <CodeBlock
                    code={`
interface ReportDocument {
  html: string;
  pageSetup?: PageSetup;            // size, orientation, margins (twips)
  headerFooter?: HeaderFooterState; // HTML, with {{page}} and {{pages}}
  pageDesign?: PageDesign;          // background, watermarks, page borders
  floatingObjects?: FloatingObject[];
}`}
                />
            </Section>

            <Section title="Entry points">
                <PropsTable
                    head="Import"
                    searchable={false}
                    rows={rows([
                        ['kvmb-report-editor', 'browser', 'The editor and everything below except the server helpers.'],
                        ['kvmb-report-editor/word', 'browser', 'Word files without the editor.'],
                        ['kvmb-report-editor/pdf', 'browser and Node', 'Gotenberg client and print helper.'],
                        ['kvmb-report-editor/excel', 'browser', 'Excel files without the editor.'],
                        ['kvmb-report-editor/server', 'Node', 'Export handler, Word files and PDF files.'],
                        ['kvmb-report-editor/styles.css', 'CSS', 'Required once in your app.'],
                    ])}
                />
                <Text>
                    <Code>AdvancedEditor</Code> is exported too: the same editor without the PDF and Excel buttons, for a host that wires
                    files up itself.
                </Text>
            </Section>
        </Page>
    );
}
