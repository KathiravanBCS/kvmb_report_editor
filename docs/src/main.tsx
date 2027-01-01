import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { createTheme } from '@mantine/core';
import { CodeHighlightAdapterProvider, createHighlightJsAdapter } from '@mantine/code-highlight';
import hljs from 'highlight.js/lib/core';
import bash from 'highlight.js/lib/languages/bash';
import typescript from 'highlight.js/lib/languages/typescript';
import { ReportEditorProvider } from 'kvmb-report-editor';

import '@mantine/core/styles.css';
import '@mantine/notifications/styles.css';
import '@mantine/code-highlight/styles.css';
import './docs.css';
import { App } from './App';

hljs.registerLanguage('bash', bash);
hljs.registerLanguage('tsx', typescript);

const theme = createTheme({
    primaryColor: 'teal',
    primaryShade: { light: 8, dark: 6 },
    defaultRadius: 'sm',
    headings: { fontWeight: '650' },
});

createRoot(document.getElementById('root')!).render(
    <StrictMode>
        <ReportEditorProvider theme={theme} defaultColorScheme="light">
            <CodeHighlightAdapterProvider adapter={createHighlightJsAdapter(hljs)}>
                <App />
            </CodeHighlightAdapterProvider>
        </ReportEditorProvider>
    </StrictMode>
);
