// Keeps pasted markup inside the page's text column. The stylesheet handles
// widths and element-level wrapping; this exists for the one thing it cannot
// reach — an inline white-space declaration, which outranks any rule we write.

import type { EditorPlugin, PluginEvent } from 'roosterjs-content-model-types';

// `pre-wrap` keeps the source's line breaks and indentation, unlike `normal`,
// so a pasted code block still reads as code once it wraps.
const WRAPPING_EQUIVALENT: Record<string, string> = {
    pre: 'pre-wrap',
    nowrap: 'normal',
};

/** Rewrite non-wrapping inline white-space values in place. */
export const fitPastedFragment = (fragment: ParentNode): void => {
    for (const element of fragment.querySelectorAll<HTMLElement>('[style*="white-space"]')) {
        const wrapping = WRAPPING_EQUIVALENT[element.style.whiteSpace];

        if (wrapping) element.style.whiteSpace = wrapping;
    }
};

export class FitPastePlugin implements EditorPlugin {
    getName() {
        return 'KvmbFitPaste';
    }

    initialize() {}

    dispose() {}

    onPluginEvent(event: PluginEvent) {
        if (event.eventType == 'beforePaste') fitPastedFragment(event.fragment);
    }
}
