import { Code, Text } from '@mantine/core';

import { PageTitle, PropsTable, Section, Snippet } from '../ui';

export const ApiPage = () => (
    <>
        <PageTitle title="API reference">Everything ships with TypeScript types; these are the parts you will use most.</PageTitle>

        <Section title="ReportEditor">
            <PropsTable
                rows={[
                    ['initialDocument', 'ReportDocument', 'The document to open. Read once: change the key to load another.'],
                    ['documentName', 'string', 'The name downloads are saved under.'],
                    ['onChange', '(html: string) => void', 'Called with the body’s HTML shortly after an edit.'],
                    ['renderPdf', 'RenderPdf', 'Makes the PDF. Without it, the print dialog opens.'],
                    ['generateDocx', 'GenerateDocx', 'Builds Word files somewhere else, such as your server.'],
                    ['onExported', '({ blob, fileName }) => void', 'Called with each file the user exports.'],
                    ['onBeforeExportWord', '() => boolean | Promise<boolean>', 'Return false to stop a Word export.'],
                    ['variablesSource', 'VariablesSource', 'Turns on template variables.'],
                    ['author', '{ name, email }', 'Who new comments are signed by.'],
                    ['readOnly', 'boolean', 'Locks headers, footers and the ribbon’s editing controls. The body stays editable; lock it with a plugin.'],
                    ['hiddenFeatures', "('importWord' | 'exportWord' | 'exportPdf' | 'importExcel' | 'exportExcel')[]", 'File buttons to leave out.'],
                    ['hiddenRibbonTabs', 'RibbonTabId[]', 'Ribbon tabs to leave out.'],
                    ['hiddenRibbonKeys', 'string[]', 'Single ribbon controls to leave out, such as htmlSource.'],
                    ['extraTrailingItems', 'RibbonItem[]', 'Your own ribbon buttons and menus.'],
                    ['extensions', '{ plugins?, domToModel?, modelToDom? }', 'RoosterJS plugins and model handlers.'],
                    ['sidePanel', 'ReactNode', 'A panel beside the page.'],
                    ['initialZoom', 'number', 'From 0.25 to 3. Defaults to 1.'],
                    ['orientation', "'portrait' | 'landscape'", 'Page orientation when the document does not set one.'],
                ]}
            />
        </Section>

        <Section title="ReportEditorHandle">
            <PropsTable
                head="Method"
                rows={[
                    ['getDocument()', 'ReportDocument', 'The whole document as JSON.'],
                    ['getHtml(), setHtml(html)', 'string', 'The body only.'],
                    ['exportWord(options?)', 'Promise<{ blob, fileName } | null>', 'Use silent: true to skip the download.'],
                    ['exportPdf(options?)', 'Promise<{ blob, fileName } | null>', 'Use download: false to keep the file to yourself. Null when it printed.'],
                    ['exportExcel(options?)', 'Promise<{ blob, fileName } | null>', 'Null when there are no tables.'],
                    ['importWord(file, mode?)', 'Promise<void>', 'Mode is replace (default) or insert.'],
                    ['importExcel(file, options?)', 'Promise<void>', 'Adds tables at the caret.'],
                    ['getPageLayout()', '{ pageCount, pages }', 'The pages as laid out now.'],
                    ['waitForLayout()', 'Promise<void>', 'Resolves when the page count has settled.'],
                    ['hasPendingChange()', 'boolean', 'True between an edit and its onChange call.'],
                    ['getEditor()', 'IEditor | null', 'The RoosterJS editor, for anything not covered here.'],
                ]}
            />
        </Section>

        <Section title="ReportDocument">
            <Snippet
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
                rows={[
                    ['kvmb-report-editor', 'browser', 'The editor and everything below except the server helpers.'],
                    ['kvmb-report-editor/word', 'browser', 'Word files without the editor.'],
                    ['kvmb-report-editor/pdf', 'browser and Node', 'Gotenberg client and print helper.'],
                    ['kvmb-report-editor/excel', 'browser', 'Excel files without the editor.'],
                    ['kvmb-report-editor/server', 'Node', 'Export handler, Word files and PDF files.'],
                    ['kvmb-report-editor/styles.css', 'CSS', 'Required once in your app.'],
                ]}
            />
            <Text>
                <Code>AdvancedEditor</Code> is exported too: the same editor without the PDF and Excel buttons, for a host that
                wires files up itself.
            </Text>
        </Section>
    </>
);
