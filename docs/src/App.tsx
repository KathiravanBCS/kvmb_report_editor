import { Suspense, useEffect, useMemo, useState } from 'react';
import {
    ActionIcon,
    AppShell,
    Center,
    Group,
    Loader,
    ScrollArea,
    Stack,
    Text,
    TextInput,
    Tooltip,
    UnstyledButton,
    em,
    useComputedColorScheme,
    useMantineColorScheme,
    useMantineTheme,
} from '@mantine/core';
import { useHotkeys, useLocalStorage, useMediaQuery } from '@mantine/hooks';
import {
    IconBrandGithub,
    IconChevronDown,
    IconHome,
    IconLayoutSidebarLeftCollapse,
    IconLayoutSidebarLeftExpand,
    IconMoon,
    IconSearch,
    IconSun,
    IconX,
} from '@tabler/icons-react';
import pkg from '../../package.json';
import { allPages, docSections, getPageBySlug, homePage } from './docsConfig';
import { HOME_SLUG, legacyTarget, pagePath, slugFromPath } from './site';
import { CurrentSlug } from './components/Doc';
import { BrandMark } from './components/BrandMark';
import { DocsSearchModal } from './components/DocsSearchModal';
import { TableOfContents } from './components/TableOfContents';

const sectionId = (label: string) => `docs-nav-${label.toLowerCase().replace(/\W+/g, '-')}`;

export function App({ initialSlug }: { initialSlug: string }) {
    const [slug, setSlug] = useState(initialSlug);
    const [searchOpened, setSearchOpened] = useState(false);
    const [navFilter, setNavFilter] = useState('');
    const theme = useMantineTheme();
    const mobile = useMediaQuery(`(max-width: ${em(theme.breakpoints.sm)})`) ?? false;
    const [mobileOpened, setMobileOpened] = useState(false);
    const [desktopHidden, setDesktopHidden] = useLocalStorage({ key: 'docs-nav-hidden', defaultValue: false });
    const [collapsedSections, setCollapsedSections] = useLocalStorage<string[]>({ key: 'docs-nav-collapsed', defaultValue: [] });

    const navVisible = mobile ? mobileOpened : !desktopHidden;
    const toggleNav = () => (mobile ? setMobileOpened((o) => !o) : setDesktopHidden((h) => !h));
    const closeMobile = () => setMobileOpened(false);
    const toggleSection = (label: string) =>
        setCollapsedSections((list) => (list.includes(label) ? list.filter((l) => l !== label) : [...list, label]));

    useHotkeys([
        ['mod+B', toggleNav],
        ['mod+K', () => setSearchOpened(true)],
    ]);

    const { toggleColorScheme } = useMantineColorScheme();
    const scheme = useComputedColorScheme('light');

    const navigate = (nextSlug: string) => {
        window.history.pushState(null, '', pagePath(nextSlug));
        setSlug(nextSlug);
        closeMobile();
        window.scrollTo({ top: 0 });
    };

    useEffect(() => {
        // Back, forward, and old `#/page` links.
        const onPopState = () => {
            const moved = legacyTarget(window.location.hash);
            if (moved) window.history.replaceState(null, '', moved);
            setSlug(slugFromPath(window.location.pathname));
            if (!window.location.hash) window.scrollTo({ top: 0 });
        };

        // Links between pages are ordinary links; a plain click changes the page without a reload.
        const onClick = (event: MouseEvent) => {
            if (event.defaultPrevented || event.button !== 0 || event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) return;
            const link = event.target instanceof Element ? event.target.closest('a') : null;
            if (!link || link.target || link.hasAttribute('download') || link.origin !== window.location.origin) return;
            if (link.hash || !allPages.some((p) => p.slug === slugFromPath(link.pathname))) return;
            event.preventDefault();
            if (link.href !== window.location.href) window.history.pushState(null, '', link.href);
            setSlug(slugFromPath(link.pathname));
            window.scrollTo({ top: 0 });
        };

        window.addEventListener('popstate', onPopState);
        document.addEventListener('click', onClick);
        return () => {
            window.removeEventListener('popstate', onPopState);
            document.removeEventListener('click', onClick);
        };
    }, []);

    // Copied section links (`/sorting#example`): the section exists only once the page has rendered.
    useEffect(() => {
        const id = window.location.hash.slice(1);
        if (id) document.getElementById(id)?.scrollIntoView();
    }, []);

    const page = getPageBySlug(slug);
    const Current = page.component;

    useEffect(() => {
        document.title = page.slug === homePage.slug ? 'KVMB Report Editor' : `${page.label} · KVMB Report Editor`;
    }, [page]);

    // Navigating to a page inside a collapsed section automatically opens that section.
    const currentSection = page.section;
    useEffect(() => {
        if (currentSection) {
            setCollapsedSections((list) => (list.includes(currentSection) ? list.filter((l) => l !== currentSection) : list));
        }
    }, [currentSection, setCollapsedSections]);

    const filteredSections = useMemo(() => {
        const q = navFilter.trim().toLowerCase();
        if (!q) return docSections;
        return docSections
            .map((sec) => ({
                ...sec,
                pages: sec.pages.filter((p) => `${p.label} ${p.description} ${(p.keywords ?? []).join(' ')}`.toLowerCase().includes(q)),
            }))
            .filter((sec) => sec.pages.length > 0);
    }, [navFilter]);

    const homeVisible = useMemo(() => {
        const q = navFilter.trim().toLowerCase();
        return !q || `${homePage.label} ${homePage.description} ${(homePage.keywords ?? []).join(' ')}`.toLowerCase().includes(q);
    }, [navFilter]);

    const navLabel = `${navVisible ? 'Hide' : 'Show'} navigation`;

    return (
        <AppShell
            header={{ height: 60 }}
            navbar={{ width: 276, breakpoint: 'sm', collapsed: { mobile: !mobileOpened, desktop: desktopHidden } }}
            padding={0}
            transitionDuration={160}
        >
            <AppShell.Header className="docs-header">
                <div className="docs-header-inner">
                    <Group gap="sm" wrap="nowrap">
                        <Tooltip label={`${navLabel} (Ctrl+B)`} position="bottom-start" withArrow>
                            <ActionIcon
                                variant="subtle"
                                color="gray"
                                size="lg"
                                onClick={toggleNav}
                                aria-label={navLabel}
                                aria-expanded={navVisible}
                                aria-controls="docs-navigation"
                                data-testid="nav-toggle"
                            >
                                {navVisible ? <IconLayoutSidebarLeftCollapse size={19} /> : <IconLayoutSidebarLeftExpand size={19} />}
                            </ActionIcon>
                        </Tooltip>

                        <a href={pagePath(HOME_SLUG)} className="docs-brand">
                            <BrandMark />
                            <span className="docs-brand-text">kvmb-report-editor</span>
                        </a>
                    </Group>

                    <nav className="docs-top-nav" aria-label="Primary">
                        <a
                            href={pagePath(HOME_SLUG)}
                            className="docs-top-link"
                            data-active={(page.section !== 'Reference' && page.slug !== 'playground') || undefined}
                        >
                            Docs
                        </a>
                        <a href={pagePath('playground')} className="docs-top-link" data-active={page.slug === 'playground' || undefined}>
                            Playground
                        </a>
                        <a href={pagePath('server')} className="docs-top-link" data-active={page.slug === 'server' || undefined}>
                            Server
                        </a>
                        <a href={pagePath('api')} className="docs-top-link" data-active={page.slug === 'api' || undefined}>
                            API
                        </a>
                    </nav>

                    <Group gap={8} wrap="nowrap">
                        <UnstyledButton
                            className="docs-search-trigger"
                            onClick={() => setSearchOpened(true)}
                            aria-label="Search documentation (Ctrl+K)"
                        >
                            <Group gap={8} wrap="nowrap">
                                <IconSearch size={14} stroke={1.8} />
                                <span className="docs-search-trigger-label">Search docs…</span>
                            </Group>
                            <span className="docs-kbd docs-search-trigger-kbd">Ctrl K</span>
                        </UnstyledButton>

                        <Tooltip label={`Switch to ${scheme === 'dark' ? 'light' : 'dark'} mode`} withArrow>
                            <ActionIcon
                                variant="default"
                                size="lg"
                                onClick={toggleColorScheme}
                                aria-label="Toggle color scheme"
                                data-testid="color-scheme-toggle"
                            >
                                {scheme === 'dark' ? <IconSun size={18} /> : <IconMoon size={18} />}
                            </ActionIcon>
                        </Tooltip>

                        <Tooltip label="GitHub repository" withArrow>
                            <ActionIcon
                                component="a"
                                href="https://github.com/KathiravanBCS/kvmb_report_editor"
                                target="_blank"
                                rel="noopener noreferrer"
                                variant="default"
                                size="lg"
                                aria-label="GitHub repository"
                            >
                                <IconBrandGithub size={18} />
                            </ActionIcon>
                        </Tooltip>
                    </Group>
                </div>
            </AppShell.Header>

            <AppShell.Navbar id="docs-navigation" aria-label="Documentation" className="docs-navbar">
                <div className="docs-nav-filter-wrap">
                    <TextInput
                        value={navFilter}
                        onChange={(e) => setNavFilter(e.currentTarget.value)}
                        placeholder="Filter pages…"
                        leftSection={<IconSearch size={14} />}
                        rightSection={
                            navFilter ? (
                                <ActionIcon
                                    variant="subtle"
                                    color="gray"
                                    size="xs"
                                    onClick={() => setNavFilter('')}
                                    aria-label="Clear filter"
                                >
                                    <IconX size={12} />
                                </ActionIcon>
                            ) : null
                        }
                        size="xs"
                        aria-label="Filter navigation pages"
                    />
                </div>

                <ScrollArea type="hover" scrollbarSize={6} px={10} py={6} flex={1}>
                    {homeVisible && (
                        <UnstyledButton
                            component="a"
                            href={pagePath(homePage.slug)}
                            className="docs-nav-link docs-nav-home"
                            data-active={page.slug === homePage.slug || undefined}
                            onClick={closeMobile}
                            aria-current={page.slug === homePage.slug ? 'page' : undefined}
                        >
                            <IconHome size={16} stroke={1.8} aria-hidden />
                            {homePage.label}
                        </UnstyledButton>
                    )}
                    {filteredSections.length === 0 && !homeVisible ? (
                        <Stack align="center" gap={4} py="xl">
                            <Text size="xs" c="dimmed">
                                No pages match “{navFilter}”
                            </Text>
                        </Stack>
                    ) : (
                        filteredSections.map((section) => {
                            const forceOpen = navFilter.trim().length > 0;
                            const open = forceOpen || !collapsedSections.includes(section.label);
                            const id = sectionId(section.label);
                            return (
                                <div key={section.label}>
                                    <UnstyledButton
                                        className="docs-nav-section"
                                        onClick={() => toggleSection(section.label)}
                                        aria-expanded={open}
                                        aria-controls={open ? id : undefined}
                                        data-collapsed={!open || undefined}
                                    >
                                        <Text component="span" fw={700} size="xs">
                                            {section.label}
                                        </Text>
                                        <IconChevronDown size={14} className="docs-nav-chevron" aria-hidden />
                                    </UnstyledButton>

                                    {open && (
                                        <div id={id} className="docs-nav-list">
                                            {section.pages.map((p) => (
                                                <UnstyledButton
                                                    key={p.slug}
                                                    component="a"
                                                    href={pagePath(p.slug)}
                                                    className="docs-nav-link"
                                                    data-active={p.slug === page.slug || undefined}
                                                    onClick={closeMobile}
                                                    aria-current={p.slug === page.slug ? 'page' : undefined}
                                                >
                                                    {p.label}
                                                </UnstyledButton>
                                            ))}
                                        </div>
                                    )}
                                </div>
                            );
                        })
                    )}
                </ScrollArea>

                <div className="docs-nav-footer">
                    <Group justify="space-between">
                        <span>v{pkg.version}</span>
                        <a
                            href="https://github.com/KathiravanBCS/kvmb_report_editor"
                            target="_blank"
                            rel="noopener noreferrer"
                            style={{ color: 'var(--docs-text-muted)', textDecoration: 'none' }}
                        >
                            GitHub
                        </a>
                    </Group>
                </div>
            </AppShell.Navbar>

            <AppShell.Main className="docs-main">
                <CurrentSlug.Provider value={page.slug}>
                    <Suspense
                        fallback={
                            <Center h={300}>
                                <Loader />
                            </Center>
                        }
                    >
                        {page.fullBleed ? (
                            <Current key={page.slug} />
                        ) : (
                            <div className="docs-layout">
                                <div className="docs-content">
                                    <Current key={page.slug} />
                                </div>
                                <TableOfContents pageKey={page.slug} />
                            </div>
                        )}
                    </Suspense>
                </CurrentSlug.Provider>
            </AppShell.Main>

            <DocsSearchModal opened={searchOpened} onClose={() => setSearchOpened(false)} onNavigate={navigate} />
        </AppShell>
    );
}
