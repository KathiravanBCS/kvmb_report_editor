/** Everything a report needs to open again exactly as it was saved. Plain JSON. */
import { mapRunning } from '../features/header-footer/headerFooter';
import type { FloatingObject } from '../features/floating/model';
import type { HeaderFooterState } from '../features/header-footer/headerFooter';
import type { PageDesign } from '../features/page-design/pageDesign';
import type { PageSetup } from '../features/pagination/pageGeometry';

export interface ReportDocument {
    html: string;
    pageSetup?: PageSetup;
    headerFooter?: HeaderFooterState;
    pageDesign?: PageDesign;
    floatingObjects?: FloatingObject[];
}

export type VariableValues = Readonly<Record<string, string | number | null | undefined>>;

const fillHtml = (html: string, values: VariableValues): string => {
    if (!html.includes('data-variable')) return html;

    const { body } = new DOMParser().parseFromString(html, 'text/html');

    for (const tag of Array.from(body.querySelectorAll<HTMLElement>('.variable-tag[data-variable]'))) {
        const name = (tag.textContent ?? '').replace(/^\s*\{\{|\}\}\s*$/g, '').trim();
        const id = tag.getAttribute('data-variable') ?? '';
        const value = Object.hasOwn(values, name) ? values[name] : Object.hasOwn(values, id) ? values[id] : undefined;
        if (value == null) continue;

        // Text, never markup: a value cannot add elements to the document.
        const filled = body.ownerDocument.createElement('span');
        filled.style.cssText = tag.style.cssText;
        String(value).split(/\r?\n/).forEach((line, index) => {
            if (index) filled.append(body.ownerDocument.createElement('br'));
            filled.append(line);
        });
        tag.replaceWith(filled);
    }

    return body.innerHTML;
};

/** The document with its `{{variable}}` tags replaced, by variable name or id; tags without a value stay. */
export const fillVariables = (document: ReportDocument, values: VariableValues): ReportDocument => {
    const { headerFooter, floatingObjects } = document;
    const fill = (html: string) => fillHtml(html, values);

    return {
        ...document,
        html: fill(document.html),
        ...(headerFooter ? { headerFooter: mapRunning(headerFooter, fill) } : {}),
        ...(floatingObjects
            ? { floatingObjects: floatingObjects.map((object) => ({ ...object, textHtml: fill(object.textHtml) })) }
            : {}),
    };
};
