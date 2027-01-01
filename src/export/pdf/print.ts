/** PDF without a server: the paginated document in the browser's own print dialog ("Save as PDF"). */
import type { PdfRequest } from './types';

export const printDocument = ({ html, page }: PdfRequest): Promise<void> =>
    new Promise((resolve, reject) => {
        const frame = document.createElement('iframe');
        const pageCss = `<style>@page{size:${page.pageWidthPx}px ${page.pageHeightPx}px;margin:0}</style>`;

        // No allow-scripts: nothing in the document can run.
        frame.setAttribute('sandbox', 'allow-same-origin allow-modals');
        frame.setAttribute('aria-hidden', 'true');
        frame.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;';
        frame.srcdoc = html.includes('</head>') ? html.replace('</head>', () => `${pageCss}</head>`) : pageCss + html;

        frame.onload = async () => {
            const target = frame.contentWindow;

            try {
                if (!target) throw new Error('The print view could not be opened.');

                await target.document.fonts.ready;
                // print() blocks until the dialog closes in most browsers; where it does not, afterprint says so.
                target.addEventListener('afterprint', () => setTimeout(() => frame.remove(), 0));
                target.focus();
                target.print();
                resolve();
            } catch (error) {
                frame.remove();
                reject(error instanceof Error ? error : new Error(String(error)));
            }
        };

        document.body.append(frame);
    });
