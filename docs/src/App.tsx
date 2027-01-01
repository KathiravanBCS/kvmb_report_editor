import { Suspense, lazy, useEffect, useState } from 'react';
import type { ComponentType } from 'react';
import {
    ActionIcon,
    Anchor,
    AppShell,
    Badge,
    Burger,
    Center,
    Group,
    Loader,
    NavLink,
    ScrollArea,
    Text,
    useComputedColorScheme,
    useMantineColorScheme,
} from '@mantine/core';
import { useDisclosure } from '@mantine/hooks';
import {
    IconBraces,
    IconBrandGithub,
    IconCode,
    IconFileTypeDocx,
    IconFileTypePdf,
    IconFileTypeXls,
    IconMoon,
    IconPencil,
    IconRocket,
    IconServer,
    IconSun,
} from '@tabler/icons-react';

import pkg from '../../package.json';
import { GettingStarted } from './pages/GettingStarted';
import { WordPage } from './pages/WordPage';
import { PdfPage } from './pages/PdfPage';
import { ExcelPage } from './pages/ExcelPage';
import { VariablesPage } from './pages/VariablesPage';
import { ServerPage } from './pages/ServerPage';
import { ApiPage } from './pages/ApiPage';

const Playground = lazy(() => import('./pages/Playground'));

const REPO = 'https://github.com/KathiravanBCS/kvmb_report_editor';

const PAGES: { id: string; label: string; icon: typeof IconCode; page: ComponentType }[] = [
    { id: 'start', label: 'Getting started', icon: IconRocket, page: GettingStarted },
    { id: 'playground', label: 'Playground', icon: IconPencil, page: Playground },
    { id: 'word', label: 'Word import and export', icon: IconFileTypeDocx, page: WordPage },
    { id: 'pdf', label: 'PDF and Gotenberg', icon: IconFileTypePdf, page: PdfPage },
    { id: 'excel', label: 'Excel tables', icon: IconFileTypeXls, page: ExcelPage },
    { id: 'variables', label: 'Template variables', icon: IconBraces, page: VariablesPage },
    { id: 'server', label: 'Server helpers', icon: IconServer, page: ServerPage },
    { id: 'api', label: 'API reference', icon: IconCode, page: ApiPage },
];

const readPage = () => PAGES.find(({ id }) => `#/${id}` == window.location.hash) ?? PAGES[0];

const ColorSchemeToggle = () => {
    const { setColorScheme } = useMantineColorScheme();
    const scheme = useComputedColorScheme('light');

    return (
        <ActionIcon
            variant="default"
            size="lg"
            aria-label={scheme == 'dark' ? 'Use light mode' : 'Use dark mode'}
            onClick={() => setColorScheme(scheme == 'dark' ? 'light' : 'dark')}
        >
            {scheme == 'dark' ? <IconSun size={18} /> : <IconMoon size={18} />}
        </ActionIcon>
    );
};

export const App = () => {
    const [current, setCurrent] = useState(readPage);
    const [menuOpen, menu] = useDisclosure(false);
    const Page = current.page;

    useEffect(() => {
        const onHashChange = () => {
            setCurrent(readPage());
            window.scrollTo(0, 0);
        };

        window.addEventListener('hashchange', onHashChange);
        return () => window.removeEventListener('hashchange', onHashChange);
    }, []);

    useEffect(() => {
        document.title = `${current.label} · KVMB Report Editor`;
    }, [current]);

    const isPlayground = current.id == 'playground';

    return (
        <AppShell
            header={{ height: 56 }}
            navbar={{ width: 250, breakpoint: 'sm', collapsed: { mobile: !menuOpen, desktop: isPlayground && !menuOpen } }}
            padding={isPlayground ? 0 : 'md'}
        >
            <AppShell.Header>
                <Group h="100%" px="md" justify="space-between" wrap="nowrap">
                    <Group gap="sm" wrap="nowrap">
                        <Burger
                            opened={menuOpen}
                            onClick={menu.toggle}
                            size="sm"
                            hiddenFrom={isPlayground ? undefined : 'sm'}
                            aria-label="Menu"
                        />
                        <Anchor href="#/start" underline="never" c="inherit">
                            <Text fw={700} style={{ whiteSpace: 'nowrap' }}>
                                KVMB Report Editor
                            </Text>
                        </Anchor>
                        <Badge variant="light" tt="none" visibleFrom="xs">
                            v{pkg.version}
                        </Badge>
                    </Group>
                    <Group gap="xs" wrap="nowrap">
                        <ActionIcon component="a" href={REPO} target="_blank" rel="noreferrer" variant="default" size="lg" aria-label="GitHub">
                            <IconBrandGithub size={18} />
                        </ActionIcon>
                        <ColorSchemeToggle />
                    </Group>
                </Group>
            </AppShell.Header>

            <AppShell.Navbar p="xs">
                <ScrollArea>
                    {PAGES.map(({ id, label, icon: Icon }) => (
                        <NavLink
                            key={id}
                            href={`#/${id}`}
                            label={label}
                            active={id == current.id}
                            leftSection={<Icon size={18} stroke={1.6} />}
                            onClick={menu.close}
                            style={{ borderRadius: 'var(--mantine-radius-sm)' }}
                        />
                    ))}
                </ScrollArea>
            </AppShell.Navbar>

            <AppShell.Main>
                <Suspense
                    fallback={
                        <Center h={300}>
                            <Loader />
                        </Center>
                    }
                >
                    {isPlayground ? (
                        <Page />
                    ) : (
                        <div className="docs-main">
                            <Page />
                        </div>
                    )}
                </Suspense>
            </AppShell.Main>
        </AppShell>
    );
};
