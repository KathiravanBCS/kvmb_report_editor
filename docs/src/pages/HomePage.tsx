import { Button, Group, Stack, Text, Title } from '@mantine/core';
import {
    IconBraces,
    IconBrandGithub,
    IconFileTypeDocx,
    IconFileTypePdf,
    IconFileTypeXls,
    IconLayoutNavbar,
    IconPencil,
    IconRocket,
    IconServer,
} from '@tabler/icons-react';
import type { ReactNode } from 'react';

import { Page, Section } from '../components/Doc';
import { pagePath } from '../site';

const REPOSITORY = 'https://github.com/KathiravanBCS/kvmb_report_editor';

const link = (slug: string, text: string) => <a href={pagePath(slug)}>{text}</a>;

const problems: { problem: string; answer: ReactNode }[] = [
    {
        problem: 'Rich text editors do not show pages',
        answer: <>The editor lays the document out on real pages, with headers, footers, footnotes and page numbers as you type.</>,
    },
    {
        problem: 'Reports still have to end up in Word',
        answer: <>{link('word', 'Word files')} are opened and saved in the browser, with numbering, tables, sections and comments.</>,
    },
    {
        problem: 'The PDF breaks somewhere else',
        answer: <>{link('pdf', 'PDF export')} hands over the finished pages, so the file breaks where the screen does.</>,
    },
];

const features: { icon: typeof IconRocket; title: string; text: ReactNode }[] = [
    {
        icon: IconLayoutNavbar,
        title: 'A ribbon like Word',
        text: <>Home, Insert, Layout, Design, References and Review tabs, built with Mantine and driven by RoosterJS.</>,
    },
    {
        icon: IconFileTypeDocx,
        title: 'Word in and out',
        text: <>{link('word', 'Import and export .docx')} in the browser, with or without the editor on screen.</>,
    },
    {
        icon: IconFileTypePdf,
        title: 'PDF files',
        text: <>The print dialog with no setup, or {link('pdf', 'Gotenberg')} for a downloaded file that matches the screen.</>,
    },
    {
        icon: IconFileTypeXls,
        title: 'Excel tables',
        text: <>{link('excel', 'Bring sheets in as tables')} and send every table in a report out as a workbook.</>,
    },
    {
        icon: IconBraces,
        title: 'Template variables',
        text: <>Authors place {link('variables', '{{tags}}')} and you fill them in when a report is made.</>,
    },
    {
        icon: IconServer,
        title: 'Server helpers',
        text: <>{link('server', 'One route')} for Word and PDF exports, plus helpers for jobs that run without a browser.</>,
    },
];

function Actions() {
    return (
        <Group gap="sm" wrap="wrap">
            <Button size="md" component="a" href={pagePath('getting-started')} leftSection={<IconRocket size={18} />}>
                Get started
            </Button>
            <Button size="md" variant="default" component="a" href={pagePath('playground')} leftSection={<IconPencil size={18} />}>
                Open the playground
            </Button>
            <Button
                size="md"
                variant="subtle"
                color="gray"
                component="a"
                href={REPOSITORY}
                target="_blank"
                rel="noopener noreferrer"
                leftSection={<IconBrandGithub size={18} />}
            >
                View code
            </Button>
        </Group>
    );
}

export function HomePage() {
    return (
        <Page title="Home" slug="home" hideHeader>
            <div className="docs-hero docs-home-hero">
                <Stack gap="lg">
                    <div className="docs-hero-meta">
                        <span>kvmb-report-editor</span>
                        <span aria-hidden="true">·</span>
                        <span>Mantine 8</span>
                        <span aria-hidden="true">·</span>
                        <span>React 19</span>
                        <span aria-hidden="true">·</span>
                        <span>RoosterJS</span>
                    </div>

                    <Title order={1} className="docs-hero-title">
                        KVMB Report Editor: <span className="docs-hero-accent">write reports that stay paginated</span>
                    </Title>

                    <Text className="docs-hero-subtitle">
                        A Word-style report editor for React. It shows real pages with headers, footers and footnotes, opens and saves Word
                        files, prints to PDF, and trades tables with Excel.
                    </Text>

                    <Actions />
                </Stack>
            </div>

            <Section title="Problems it solves" id="problems">
                <div className="docs-home-problems">
                    {problems.map((item) => (
                        <div key={item.problem} className="docs-home-problem">
                            <Text size="sm" fw={700}>
                                {item.problem}
                            </Text>
                            <Text size="sm" c="dimmed" style={{ lineHeight: 1.6 }}>
                                {item.answer}
                            </Text>
                        </div>
                    ))}
                </div>
            </Section>

            <Section title="Features" id="features">
                <div className="docs-home-features">
                    {features.map((feature) => {
                        const Icon = feature.icon;
                        return (
                            <div key={feature.title} className="docs-home-feature">
                                <div className="docs-home-feature-icon" aria-hidden="true">
                                    <Icon size={24} stroke={1.8} />
                                </div>
                                <Title order={3} size="h4">
                                    {feature.title}
                                </Title>
                                <Text size="sm" c="dimmed" style={{ lineHeight: 1.65 }}>
                                    {feature.text}
                                </Text>
                            </div>
                        );
                    })}
                </div>
            </Section>

            <Section title="Start building" id="start-building">
                <Text size="sm" c="dimmed">
                    {link('getting-started', 'Getting started')} shows the editor in a few lines, and the {link('api', 'API reference')}{' '}
                    lists every prop and method.
                </Text>
                <Actions />
            </Section>
        </Page>
    );
}
