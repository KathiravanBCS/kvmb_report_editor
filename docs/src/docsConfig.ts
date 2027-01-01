import { lazy } from 'react';
import type { ComponentType } from 'react';

import { ApiPage } from './pages/ApiPage';
import { ExcelPage } from './pages/ExcelPage';
import { GettingStartedPage } from './pages/GettingStarted';
import { HomePage } from './pages/HomePage';
import { PdfPage } from './pages/PdfPage';
import { ServerPage } from './pages/ServerPage';
import { VariablesPage } from './pages/VariablesPage';
import { WordPage } from './pages/WordPage';

// The editor is the heavy part of the site, so it loads when the playground opens.
const PlaygroundPage = lazy(() => import('./pages/Playground'));

export interface PageEntry {
    slug: string;
    label: string;
    section: string;
    description: string;
    keywords?: string[];
    component: ComponentType;
    /** Fills the whole area under the header, without the page column and table of contents. */
    fullBleed?: boolean;
}

export interface NavSection {
    label: string;
    pages: PageEntry[];
}

type Entry = Omit<PageEntry, 'section'>;

const section = (label: string, pages: Entry[]): NavSection => ({ label, pages: pages.map((page) => ({ ...page, section: label })) });

/** The order is also the order of the previous/next links. */
export const docSections: NavSection[] = [
    section('Start here', [
        {
            slug: 'getting-started',
            label: 'Getting started',
            description: 'Install kvmb-report-editor, import its styles, and show your first paginated report.',
            keywords: ['install', 'setup', 'npm', 'quickstart', 'provider', 'mantine', 'save', 'getDocument'],
            component: GettingStartedPage,
        },
        {
            slug: 'playground',
            label: 'Playground',
            description: 'The full editor with a sample report: ribbon, pages, variables and every export.',
            keywords: ['demo', 'try', 'editor', 'ribbon', 'live'],
            component: PlaygroundPage,
            fullBleed: true,
        },
    ]),
    section('Files', [
        {
            slug: 'word',
            label: 'Word import and export',
            description: 'Open and save .docx files in the browser, with or without the editor.',
            keywords: ['docx', 'word', 'import', 'export', 'convertDocxToHtml', 'generateDocx'],
            component: WordPage,
        },
        {
            slug: 'pdf',
            label: 'PDF and Gotenberg',
            description: 'Print to PDF with no setup, or render files through Gotenberg.',
            keywords: ['pdf', 'gotenberg', 'print', 'renderPdf', 'fonts', 'registerFonts'],
            component: PdfPage,
        },
        {
            slug: 'excel',
            label: 'Excel tables',
            description: 'Bring sheets in as tables and send a report’s tables out as a workbook.',
            keywords: ['xlsx', 'excel', 'exceljs', 'importExcel', 'exportTablesToExcel', 'exportRowsToExcel'],
            component: ExcelPage,
        },
    ]),
    section('Templates', [
        {
            slug: 'variables',
            label: 'Template variables',
            description: 'Let authors place {{tags}} and fill them in when a report is made.',
            keywords: ['variables', 'tags', 'template', 'fillVariables', 'variablesSource', 'merge'],
            component: VariablesPage,
        },
    ]),
    section('Reference', [
        {
            slug: 'server',
            label: 'Server helpers',
            description: 'One route for Word and PDF exports, and helpers for jobs without a browser.',
            keywords: ['node', 'server', 'createExportHandler', 'jsdom', 'undici', 'nextjs'],
            component: ServerPage,
        },
        {
            slug: 'api',
            label: 'API reference',
            description: 'ReportEditor props, the ReportEditorHandle methods, ReportDocument and the entry points.',
            keywords: ['props', 'methods', 'ref', 'handle', 'types', 'exports'],
            component: ApiPage,
        },
    ]),
];

/** The landing page. It sits above the sections in the menu. */
export const homePage: PageEntry = {
    slug: 'home',
    label: 'Home',
    section: 'Home',
    description: 'What the report editor does and where to start.',
    keywords: ['home', 'overview', 'features', 'introduction'],
    component: HomePage,
};

export const allPages: PageEntry[] = [homePage, ...docSections.flatMap((s) => s.pages)];

export function getPageBySlug(slug: string): PageEntry {
    return allPages.find((p) => p.slug === slug) ?? allPages[0];
}

export function getAdjacentPages(slug: string): { prev: PageEntry | null; next: PageEntry | null } {
    const index = allPages.findIndex((p) => p.slug === slug);
    if (index === -1) return { prev: null, next: allPages[1] ?? null };
    return {
        prev: index > 0 ? allPages[index - 1] : null,
        next: index < allPages.length - 1 ? allPages[index + 1] : null,
    };
}

export interface SearchEntry {
    id: string;
    title: string;
    subtitle: string;
    group: string;
    slug: string;
    keywords: string[];
}

const api = (title: string, subtitle: string, slug: string, keywords: string[] = []): SearchEntry => ({
    id: `api:${title}`,
    title,
    subtitle,
    group: 'API & Props',
    slug,
    keywords,
});

export const searchEntries: SearchEntry[] = [
    ...allPages.map((p) => ({
        id: `page:${p.slug}`,
        title: p.label,
        subtitle: p.description,
        group: p.section,
        slug: p.slug,
        keywords: p.keywords ?? [],
    })),
    api('getDocument()', 'The whole document as JSON, ready to store and pass back as initialDocument', 'getting-started', [
        'save',
        'json',
    ]),
    api('renderPdf', 'Makes the PDF; without it Export PDF opens the print dialog', 'pdf', ['prop', 'gotenberg', 'createServerRenderer']),
    api('convertDocxToHtml()', 'Read a .docx file into HTML, without the editor', 'word', ['import', 'kvmb-report-editor/word']),
    api('generateDocx()', 'Build a .docx file from HTML in the browser or in Node', 'word', ['export', 'kvmb-report-editor/word']),
    api('importExcel()', 'Read the sheets of an .xlsx file as HTML tables', 'excel', ['kvmb-report-editor/excel']),
    api('exportTablesToExcel()', 'Put every table of a document on a sheet of its own', 'excel', ['xlsx', 'download']),
    api('fillVariables()', 'Replace {{tags}} in the body, headers, footers and text boxes', 'variables', ['template', 'merge']),
    api('variablesSource', 'Turns on the Variables panel and “Map with variable”', 'variables', ['prop']),
    api('createExportHandler()', 'One web-standard route for Word and PDF exports', 'server', ['nextjs', 'hono', 'bun', 'route']),
    api('registerFonts()', 'Embed licensed fonts so the PDF matches the screen', 'pdf', ['fonts']),
    api('hiddenRibbonTabs', 'Ribbon tabs to leave out', 'api', ['prop', 'ribbon']),
    api('extraTrailingItems', 'Your own ribbon buttons and menus', 'api', ['prop', 'ribbon', 'RibbonItem']),
];
