import { Code, Text } from '@mantine/core';

import { PageTitle, PropsTable, Section, Snippet } from '../ui';

export const VariablesPage = () => (
    <>
        <PageTitle title="Template variables">
            Let authors place <Code fz="inherit">{'{{client_name}}'}</Code> tags, then fill them in when a report is made.
        </PageTitle>

        <Section title="Offer variables">
            <Text>
                Pass a <Code>variablesSource</Code> and the editor gains a Variables panel and “Map with variable”, which turns
                selected text into a tag. Without one, those controls stay hidden.
            </Text>
            <Snippet
                code={`
<ReportEditor
  variablesSource={{
    variables: [
      { variable_id: 1, variable_name: 'client_name', variable_desc: 'Who the report is for' },
    ],
    // Leave out to keep the list read-only
    onCreateVariable: (request) => api.createVariable(request),
  }}
/>`}
            />
            <PropsTable
                head="Field"
                rows={[
                    ['variables', 'Variable[]', 'The list to choose from.'],
                    ['isLoading, error', 'boolean', 'What the panel shows while the list loads or fails.'],
                    ['onCreateVariable', '(request) => Promise<Variable>', 'Saves a new variable. Reject to show your error in the form.'],
                    ['entityTypes', 'string[]', 'Choices for the new variable’s entity type.'],
                    ['emptyText', 'string', 'Shown when the list is empty.'],
                    ['headerActions', 'ReactNode', 'Extra controls in the panel’s header.'],
                ]}
            />
        </Section>

        <Section title="Fill them in">
            <Text>
                <Code>fillVariables</Code> replaces tags in the body, headers, footers and text boxes, by name or id. Values are
                added as text, so they cannot inject markup. Tags without a value are left as they are.
            </Text>
            <Snippet
                code={`
import { fillVariables } from 'kvmb-report-editor';

const report = fillVariables(template, {
  client_name: 'Acme Trading',
  report_date: '30 June 2026',
});

<ReportEditor key={reportId} initialDocument={report} />`}
            />
            <Text>It uses the browser’s DOM parser, so call it in the browser.</Text>
        </Section>
    </>
);
