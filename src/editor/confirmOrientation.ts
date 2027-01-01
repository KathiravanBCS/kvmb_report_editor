// Asks before the page orientation changes: the page width changes, so every page is laid out
// again and the author should review it. Used by the ribbon, Page setup and the hosts' own pickers.
import { modals } from '@mantine/modals';

import { CONFIRM_Z_INDEX } from './confirmRemoval';

export type PageOrientation = 'portrait' | 'landscape';

/** Runs `apply` once the user confirms; with no actual change it runs straight away. */
export const confirmOrientationChange = (
    from: PageOrientation,
    to: PageOrientation,
    apply: () => void
): void => {
    if (from == to) {
        apply();
        return;
    }

    const name = to == 'landscape' ? 'Landscape' : 'Portrait';

    modals.openConfirmModal({
        title: `Change to ${name}?`,
        children:
            `The page becomes ${to == 'landscape' ? 'wider' : 'narrower'}, so every page is laid out ` +
            'again: lines, tables, pictures and page breaks can move to a different place or page. ' +
            'After the change, please check the content on every page.',
        labels: { confirm: `Change to ${name}`, cancel: 'Cancel' },
        centered: true,
        zIndex: CONFIRM_Z_INDEX,
        onConfirm: apply,
    });
};
