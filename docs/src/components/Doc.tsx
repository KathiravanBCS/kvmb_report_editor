import { Suspense, createContext, useContext, useMemo, useState, type ComponentType, type ReactNode } from 'react';
import {
    ActionIcon,
    Box,
    Breadcrumbs,
    Button,
    Code,
    CopyButton,
    Group,
    Kbd as MantineKbd,
    Loader,
    SegmentedControl,
    Stack,
    Table,
    Text,
    TextInput,
    Title,
    Tooltip,
} from '@mantine/core';
import { CodeHighlight } from '@mantine/code-highlight';
import {
    IconAlertTriangle,
    IconArrowLeft,
    IconArrowRight,
    IconCheck,
    IconChevronRight,
    IconCode,
    IconCopy,
    IconInfoCircle,
    IconLink,
    IconRefresh,
    IconSearch,
} from '@tabler/icons-react';
import { getAdjacentPages, getPageBySlug } from '../docsConfig';
import { HOME_SLUG, SITE_URL, pagePath } from '../site';

/** URL-safe id for a heading, used by the table of contents. */
export function slugify(text: string): string {
    return text
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, '-')
        .replace(/^-|-$/g, '');
}

/** Slug of the page on screen. */
export const CurrentSlug = createContext(HOME_SLUG);

export function Page({
    title,
    intro,
    section,
    slug,
    hideHeader = false,
    children,
}: {
    title: string;
    intro?: ReactNode;
    section?: string;
    slug?: string;
    hideHeader?: boolean;
    children: ReactNode;
}) {
    const currentSlug = useContext(CurrentSlug);
    const resolvedSlug = slug ?? currentSlug;
    const entry = getPageBySlug(resolvedSlug);
    const resolvedSection = section ?? entry.section;
    const { prev, next } = getAdjacentPages(entry.slug);

    return (
        <Stack gap="xl" className="docs-prose">
            {!hideHeader && (
                <div className="docs-page-header">
                    <Breadcrumbs separator={<IconChevronRight size={13} style={{ opacity: 0.45 }} />} mb="sm">
                        <a href={pagePath(HOME_SLUG)} className="docs-breadcrumb-link">
                            Docs
                        </a>
                        <Text size="xs" c="dimmed" fw={500}>
                            {resolvedSection}
                        </Text>
                        <Text size="xs" fw={600}>
                            {title}
                        </Text>
                    </Breadcrumbs>

                    <Title order={1} className="docs-page-title">
                        {title}
                    </Title>

                    {intro && (
                        <Text className="docs-page-intro" mt="sm">
                            {intro}
                        </Text>
                    )}

                    <div className="docs-meta-line" style={{ marginTop: 14 }}>
                        <span>kvmb-report-editor</span>
                        <span aria-hidden="true">·</span>
                        <span>Mantine 8</span>
                        <span aria-hidden="true">·</span>
                        <span>React 19</span>
                    </div>
                </div>
            )}

            {children}

            {(prev || next) && (
                <nav className="docs-pager" aria-label="Page navigation">
                    {prev ? (
                        <a href={pagePath(prev.slug)} className="docs-pager-link">
                            <Group gap={6} c="dimmed">
                                <IconArrowLeft size={14} aria-hidden />
                                <Text size="xs" fw={500}>
                                    Previous
                                </Text>
                            </Group>
                            <Text size="sm" fw={600}>
                                {prev.label}
                            </Text>
                        </a>
                    ) : (
                        <div />
                    )}
                    {next && (
                        <a href={pagePath(next.slug)} className="docs-pager-link" data-align="right">
                            <Group gap={6} c="dimmed">
                                <Text size="xs" fw={500}>
                                    Next
                                </Text>
                                <IconArrowRight size={14} aria-hidden />
                            </Group>
                            <Text size="sm" fw={600}>
                                {next.label}
                            </Text>
                        </a>
                    )}
                </nav>
            )}
        </Stack>
    );
}

export function Section({ title, children, id }: { title: string; children: ReactNode; id?: string }) {
    const sectionId = id ?? slugify(title);
    const pageUrl = `${SITE_URL}${pagePath(useContext(CurrentSlug))}`;

    return (
        <Stack gap="sm" component="section" className="docs-section">
            <div className="docs-section-heading">
                <Title order={2} size="h2" id={sectionId} data-toc={title} className="docs-section-title" tabIndex={-1}>
                    {title}
                </Title>
                <CopyButton value={`${pageUrl}#${sectionId}`} timeout={1800}>
                    {({ copied, copy }) => (
                        <Tooltip label={copied ? 'Link copied' : 'Copy section link'} withArrow position="right">
                            <ActionIcon
                                variant="subtle"
                                size="sm"
                                className="docs-anchor-btn"
                                data-copied={copied || undefined}
                                onClick={copy}
                                aria-label={`Copy link to ${title}`}
                            >
                                {copied ? <IconCheck size={14} /> : <IconLink size={14} />}
                            </ActionIcon>
                        </Tooltip>
                    )}
                </CopyButton>
            </div>
            {children}
        </Stack>
    );
}

export function Callout({ title, tone = 'info', children }: { title: string; tone?: 'info' | 'warning' | 'neutral'; children: ReactNode }) {
    const Icon = tone === 'warning' ? IconAlertTriangle : IconInfoCircle;
    const iconColor = tone === 'warning' ? 'var(--mantine-color-yellow-7)' : 'var(--docs-accent-text)';

    return (
        <div className="docs-callout" data-tone={tone} role="note">
            <Group gap={10} align="flex-start" wrap="nowrap">
                <Icon size={18} style={{ color: iconColor, flexShrink: 0, marginTop: 2 }} aria-hidden />
                <div style={{ minWidth: 0 }}>
                    <Text size="sm" fw={600} mb={4}>
                        {title}
                    </Text>
                    <Text size="sm" component="div" c="dimmed" style={{ lineHeight: 1.6 }}>
                        {children}
                    </Text>
                </div>
            </Group>
        </div>
    );
}

/** Long snippets start collapsed with an "Expand code" button, like mantine.dev. */
const COLLAPSE_AFTER_LINES = 20;

export function CodeBlock({
    code,
    language = 'tsx',
    title,
    expandable,
}: {
    code: string;
    language?: string;
    title?: string;
    expandable?: boolean;
}) {
    const trimmed = code.trim();
    const long = expandable ?? trimmed.split('\n').length > COLLAPSE_AFTER_LINES;

    return (
        <Box className="docs-code-shell">
            {title && (
                <div className="docs-code-header">
                    <span>{title}</span>
                    <CopyButton value={trimmed} timeout={1800}>
                        {({ copied, copy }) => (
                            <Tooltip label={copied ? 'Copied' : 'Copy snippet'} withArrow>
                                <ActionIcon
                                    variant="subtle"
                                    size="sm"
                                    color={copied ? 'teal' : 'gray'}
                                    onClick={copy}
                                    aria-label="Copy code"
                                >
                                    {copied ? <IconCheck size={14} /> : <IconCopy size={14} />}
                                </ActionIcon>
                            </Tooltip>
                        )}
                    </CopyButton>
                </div>
            )}
            <CodeHighlight
                className="docs-code"
                code={trimmed}
                language={language}
                withCopyButton={!title}
                withExpandButton={long}
                defaultExpanded={!long}
                maxCollapsedHeight={340}
                expandCodeLabel="Expand code"
                collapseCodeLabel="Collapse code"
            />
        </Box>
    );
}

/** Package manager switcher matching mantine.dev installation blocks. */
export function PackageInstallBlock({ packages, optionalPackages }: { packages: string; optionalPackages?: string }) {
    const [pm, setPm] = useState<'npm' | 'pnpm' | 'yarn' | 'bun'>('npm');

    const command = useMemo(() => {
        const install = {
            npm: `npm install ${packages}`,
            pnpm: `pnpm add ${packages}`,
            yarn: `yarn add ${packages}`,
            bun: `bun add ${packages}`,
        }[pm];

        if (!optionalPackages) return install;
        const opt = {
            npm: `npm install ${optionalPackages}`,
            pnpm: `pnpm add ${optionalPackages}`,
            yarn: `yarn add ${optionalPackages}`,
            bun: `bun add ${optionalPackages}`,
        }[pm];
        return `${install}\n\n# Optional – server helpers only\n${opt}`;
    }, [pm, packages, optionalPackages]);

    return (
        <Box className="docs-code-shell">
            <div className="docs-code-header">
                <SegmentedControl
                    size="xs"
                    value={pm}
                    onChange={(v) => setPm(v as typeof pm)}
                    data={[
                        { label: 'npm', value: 'npm' },
                        { label: 'pnpm', value: 'pnpm' },
                        { label: 'yarn', value: 'yarn' },
                        { label: 'bun', value: 'bun' },
                    ]}
                    aria-label="Package manager"
                />
                <CopyButton value={command} timeout={1800}>
                    {({ copied, copy }) => (
                        <Button
                            variant="subtle"
                            size="xs"
                            color={copied ? 'teal' : 'gray'}
                            leftSection={copied ? <IconCheck size={14} /> : <IconCopy size={14} />}
                            onClick={copy}
                        >
                            {copied ? 'Copied' : 'Copy'}
                        </Button>
                    )}
                </CopyButton>
            </div>
            <CodeHighlight className="docs-code" code={command} language="bash" withCopyButton={false} />
        </Box>
    );
}

export interface DemoCodeFile {
    name: string;
    code: string;
    language?: string;
}

/** Live demo with header actions and tabbed source files. */
export function Demo({
    component: Component,
    code,
    files,
    title,
    description,
    fileName,
    defaultCodeOpen = false,
}: {
    component: ComponentType;
    code: string;
    files?: DemoCodeFile[];
    title?: string;
    description?: string;
    fileName?: string;
    defaultCodeOpen?: boolean;
}) {
    const [codeOpen, setCodeOpen] = useState(defaultCodeOpen);
    const [resetKey, setResetKey] = useState(0);
    const [activeTab, setActiveTab] = useState(0);

    const tabs = useMemo<DemoCodeFile[]>(() => {
        if (files && files.length > 0) return files.map((f) => ({ ...f, code: f.code.trim() }));
        return [{ name: fileName ?? 'Example.tsx', code: code.trim(), language: 'tsx' }];
    }, [code, fileName, files]);

    const currentFile = tabs[Math.min(activeTab, tabs.length - 1)];

    return (
        <Box className="docs-demo">
            <div className="docs-demo-header">
                <div style={{ minWidth: 0 }}>
                    <Text size="sm" fw={600} truncate>
                        {title ?? 'Interactive preview'}
                    </Text>
                    {description && (
                        <Text size="xs" c="dimmed" truncate>
                            {description}
                        </Text>
                    )}
                </div>
                <Group gap={6} wrap="nowrap">
                    <Tooltip label="Reset demo state" withArrow>
                        <ActionIcon variant="default" size="md" onClick={() => setResetKey((k) => k + 1)} aria-label="Reset demo">
                            <IconRefresh size={15} />
                        </ActionIcon>
                    </Tooltip>
                    <CopyButton value={currentFile.code} timeout={1800}>
                        {({ copied, copy }) => (
                            <Tooltip label={copied ? `Copied ${currentFile.name}` : `Copy ${currentFile.name}`} withArrow>
                                <ActionIcon
                                    variant="default"
                                    size="md"
                                    color={copied ? 'teal' : undefined}
                                    onClick={copy}
                                    aria-label="Copy demo code"
                                >
                                    {copied ? <IconCheck size={15} /> : <IconCopy size={15} />}
                                </ActionIcon>
                            </Tooltip>
                        )}
                    </CopyButton>
                    <Button
                        variant={codeOpen ? 'light' : 'default'}
                        size="xs"
                        leftSection={<IconCode size={15} />}
                        onClick={() => setCodeOpen((o) => !o)}
                        aria-expanded={codeOpen}
                    >
                        {codeOpen ? 'Hide code' : 'Show code'}
                    </Button>
                </Group>
            </div>

            <div className="docs-demo-preview">
                <Suspense
                    fallback={
                        <Group justify="center" py="xl">
                            <Loader size="sm" />
                        </Group>
                    }
                >
                    <Component key={resetKey} />
                </Suspense>
            </div>

            {codeOpen && (
                <div className="docs-demo-code-wrap">
                    <div className="docs-demo-file-tabs" role="tablist" aria-label="Example source files">
                        {tabs.map((tab, idx) => {
                            const active = idx === Math.min(activeTab, tabs.length - 1);
                            return (
                                <button
                                    key={tab.name}
                                    type="button"
                                    role="tab"
                                    aria-selected={active}
                                    data-active={active || undefined}
                                    className="docs-demo-file-tab"
                                    onClick={() => setActiveTab(idx)}
                                >
                                    <span className="docs-demo-file-tab-icon" aria-hidden>
                                        {'{}'}
                                    </span>
                                    <span>{tab.name}</span>
                                </button>
                            );
                        })}
                        <div className="docs-demo-file-tabs-spacer" />
                        <CopyButton value={currentFile.code} timeout={1800}>
                            {({ copied, copy }) => (
                                <Tooltip label={copied ? 'Copied' : `Copy ${currentFile.name}`} withArrow>
                                    <ActionIcon
                                        variant="subtle"
                                        size="sm"
                                        color={copied ? 'teal' : 'gray'}
                                        onClick={copy}
                                        aria-label={`Copy ${currentFile.name}`}
                                        mr={8}
                                    >
                                        {copied ? <IconCheck size={14} /> : <IconCopy size={14} />}
                                    </ActionIcon>
                                </Tooltip>
                            )}
                        </CopyButton>
                    </div>
                    <CodeHighlight
                        className="docs-demo-code"
                        code={currentFile.code}
                        language={currentFile.language ?? (currentFile.name.endsWith('.json') ? 'json' : 'tsx')}
                        withCopyButton={false}
                    />
                </div>
            )}
        </Box>
    );
}

export interface PropRow {
    name: string;
    type: string;
    default?: string;
    description: ReactNode;
    category?: string;
}

export function PropsTable({ rows, searchable, head = 'Prop' }: { rows: PropRow[]; searchable?: boolean; head?: string }) {
    const withDefaults = rows.some((r) => r.default);
    const [query, setQuery] = useState('');
    const [category, setCategory] = useState('All');

    const showSearch = searchable ?? rows.length > 8;
    const categories = useMemo(() => {
        const set = new Set<string>();
        for (const r of rows) {
            if (r.category) set.add(r.category);
        }
        return set.size > 1 ? ['All', ...Array.from(set)] : [];
    }, [rows]);

    const filtered = useMemo(() => {
        const q = query.trim().toLowerCase();
        return rows.filter((r) => {
            if (category !== 'All' && r.category !== category) return false;
            if (!q) return true;
            const descText = typeof r.description === 'string' ? r.description : '';
            return `${r.name} ${r.type} ${r.default ?? ''} ${descText}`.toLowerCase().includes(q);
        });
    }, [rows, query, category]);

    return (
        <Stack gap="xs">
            {(showSearch || categories.length > 0) && (
                <Group justify="space-between" gap="sm" wrap="wrap">
                    {showSearch && (
                        <TextInput
                            value={query}
                            onChange={(e) => setQuery(e.currentTarget.value)}
                            placeholder={`Filter by name, type, or description…`}
                            leftSection={<IconSearch size={15} />}
                            size="xs"
                            w={{ base: '100%', sm: 300 }}
                            aria-label="Filter props"
                        />
                    )}
                    <Group gap="sm" wrap="wrap">
                        {categories.length > 0 && (
                            <SegmentedControl
                                size="xs"
                                value={category}
                                onChange={setCategory}
                                data={categories}
                                aria-label="Filter by category"
                            />
                        )}
                        <Text size="xs" c="dimmed" style={{ fontVariantNumeric: 'tabular-nums' }}>
                            {filtered.length} of {rows.length}
                        </Text>
                    </Group>
                </Group>
            )}

            <div className="docs-table-wrap">
                <Table.ScrollContainer minWidth={720}>
                    <Table striped highlightOnHover verticalSpacing={8} horizontalSpacing="md" fz="sm">
                        <Table.Thead>
                            <Table.Tr>
                                <Table.Th w={220}>{head}</Table.Th>
                                <Table.Th w={270}>Type</Table.Th>
                                {withDefaults && <Table.Th w={110}>Default</Table.Th>}
                                <Table.Th>Description</Table.Th>
                            </Table.Tr>
                        </Table.Thead>
                        <Table.Tbody>
                            {filtered.length === 0 ? (
                                <Table.Tr>
                                    <Table.Td colSpan={withDefaults ? 4 : 3}>
                                        <Text size="sm" c="dimmed" ta="center" py="md">
                                            No props match “{query}”.
                                        </Text>
                                    </Table.Td>
                                </Table.Tr>
                            ) : (
                                filtered.map((r) => (
                                    <Table.Tr key={r.name}>
                                        <Table.Td>
                                            <Code fw={600} c="blue">
                                                {r.name}
                                            </Code>
                                        </Table.Td>
                                        <Table.Td>
                                            <Code fz="xs">{r.type}</Code>
                                        </Table.Td>
                                        {withDefaults && (
                                            <Table.Td>
                                                {r.default ? (
                                                    <Code fz="xs">{r.default}</Code>
                                                ) : (
                                                    <Text size="xs" c="dimmed">
                                                        –
                                                    </Text>
                                                )}
                                            </Table.Td>
                                        )}
                                        <Table.Td>{r.description}</Table.Td>
                                    </Table.Tr>
                                ))
                            )}
                        </Table.Tbody>
                    </Table>
                </Table.ScrollContainer>
            </div>
        </Stack>
    );
}

export function Kbd({ children }: { children: ReactNode }) {
    return <MantineKbd size="xs">{children}</MantineKbd>;
}
