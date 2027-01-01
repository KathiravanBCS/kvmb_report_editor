// Asks before a command removes something from the whole document (a header, the watermarks, the
// table of contents…). Every ribbon and dialog removal goes through this, so they all ask the same way.
import { modals } from '@mantine/modals';

export interface RemovalMessage {
    title: string;
    message: string;
}

/** Above every editor dialog (the watermark dialog sits at 9998) and the ribbon's colour dropdown. */
export const CONFIRM_Z_INDEX = 10100;

/** Runs `remove` once the user confirms. With nothing to remove (`needed` false) it runs straight away. */
export const confirmRemoval = (
    { title, message }: RemovalMessage,
    remove: () => void,
    needed = true
): void => {
    if (!needed) {
        remove();
        return;
    }

    modals.openConfirmModal({
        title,
        children: message,
        labels: { confirm: 'Remove', cancel: 'Cancel' },
        confirmProps: { color: 'red' },
        centered: true,
        zIndex: CONFIRM_Z_INDEX,
        onConfirm: remove,
    });
};

export const REMOVALS = {
    header: {
        title: 'Remove header?',
        message:
            'The header on this page, and on every page that shares it, will be removed.',
    },
    footer: {
        title: 'Remove footer?',
        message:
            'The footer on this page, and on every page that shares it, will be removed.',
    },
    pageNumbers: {
        title: 'Remove page numbers?',
        message: 'Every page number in the headers and footers will be removed.',
    },
    pageWatermark: {
        title: 'Remove this watermark?',
        message:
            'The watermark on this page, and on every page that shares it, will be removed.',
    },
    allWatermarks: {
        title: 'Remove all watermarks?',
        message: 'Every watermark in this document will be removed.',
    },
    pageColor: {
        title: 'Remove page color?',
        message: 'The page color will be removed from every page.',
    },
    pageDesign: {
        title: 'Clear page design?',
        message: 'The page color, every watermark and the page borders will be removed.',
    },
    toc: {
        title: 'Remove table of contents?',
        message:
            'The table of contents will be removed. You can insert it again from Insert ▸ Table of Contents.',
    },
    pageSpecificRunning: {
        title: 'Remove all page-specific headers and footers?',
        message:
            'Every page set to its own header or footer goes back to the document’s main header and footer.',
    },
} satisfies Record<string, RemovalMessage>;
