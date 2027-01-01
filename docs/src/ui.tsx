import type { ReactNode } from 'react';
import { Code, Paper, Table, Text, Title } from '@mantine/core';
import { CodeHighlight } from '@mantine/code-highlight';

export const PageTitle = ({ title, children }: { title: string; children: ReactNode }) => (
    <header>
        <Title order={1} mb="xs">
            {title}
        </Title>
        <Text size="lg" c="dimmed">
            {children}
        </Text>
    </header>
);

export const Section = ({ title, children }: { title: string; children: ReactNode }) => (
    <section>
        <Title order={2} size="h3">
            {title}
        </Title>
        {children}
    </section>
);

export const Snippet = ({ code, language = 'tsx' }: { code: string; language?: 'tsx' | 'bash' }) => (
    <CodeHighlight code={code.trim()} language={language} my="md" radius="sm" />
);

export const Demo = ({ children }: { children: ReactNode }) => (
    <Paper withBorder p="md" my="md">
        {children}
    </Paper>
);

export type PropRow = [name: string, type: string, description: ReactNode];

export const PropsTable = ({ rows, head = 'Prop' }: { rows: PropRow[]; head?: string }) => (
    <Table.ScrollContainer minWidth={600} my="md">
        <Table verticalSpacing="sm" layout="fixed">
            <Table.Thead>
                <Table.Tr>
                    <Table.Th w="26%">{head}</Table.Th>
                    <Table.Th w="32%">Type</Table.Th>
                    <Table.Th>What it does</Table.Th>
                </Table.Tr>
            </Table.Thead>
            <Table.Tbody>
                {rows.map(([name, type, description]) => (
                    <Table.Tr key={name}>
                        <Table.Td style={{ verticalAlign: 'top', overflowWrap: 'anywhere' }}>
                            <Code>{name}</Code>
                        </Table.Td>
                        <Table.Td style={{ verticalAlign: 'top', overflowWrap: 'anywhere' }}>
                            <Text size="xs" ff="monospace" c="dimmed">
                                {type}
                            </Text>
                        </Table.Td>
                        <Table.Td style={{ verticalAlign: 'top' }}>
                            <Text size="sm">{description}</Text>
                        </Table.Td>
                    </Table.Tr>
                ))}
            </Table.Tbody>
        </Table>
    </Table.ScrollContainer>
);
