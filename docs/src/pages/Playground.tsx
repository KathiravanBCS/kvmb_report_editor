import { useState } from 'react';
import { ReportEditor, createServerRenderer } from 'kvmb-report-editor';
import type { Variable } from 'kvmb-report-editor';

import { SAMPLE_DOCUMENT, SAMPLE_VARIABLES } from '../../../examples/data';

// Set VITE_PDF_URL=/api/export/pdf and run the example export server to get real PDF files.
const PDF_URL = import.meta.env.VITE_PDF_URL as string | undefined;
const renderPdf = PDF_URL ? createServerRenderer(PDF_URL) : undefined;

const AUTHOR = { name: 'Docs visitor', email: 'visitor@example.com' };

export default function PlaygroundPage() {
    const [variables, setVariables] = useState<Variable[]>(SAMPLE_VARIABLES);

    return (
        <div className="docs-playground">
            <ReportEditor
                initialDocument={SAMPLE_DOCUMENT}
                documentName="Quarterly sales review"
                author={AUTHOR}
                renderPdf={renderPdf}
                defaultVariablesPanelOpen={false}
                variablesSource={{
                    variables,
                    onCreateVariable: (request) => {
                        const created = { ...request, variable_id: Date.now() };
                        setVariables((list) => [...list, created]);
                        return created;
                    },
                }}
            />
        </div>
    );
}
