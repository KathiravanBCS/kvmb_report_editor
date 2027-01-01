import { runRibbonControl } from '../../components/ribbon/controls';
import type { RibbonContext } from '../../core/editor.types';
import type { WordShortcutAction } from './wordShortcuts';

/** `pageBreak` is Ctrl+Enter off a link, sent by OpenLinkPlugin rather than matched by WordShortcutPlugin. */
export const runWordShortcut = (action: WordShortcutAction | 'pageBreak', ctx: RibbonContext) => {
    switch (action) {
        case 'pageBreak':
            return runRibbonControl(ctx, 'insertPageBreak');
        case 'alignLeft':
        case 'alignCenter':
        case 'alignRight':
            return runRibbonControl(ctx, action);
        case 'justify':
            return runRibbonControl(ctx, 'alignJustify');
        case 'lineSingle':
            return runRibbonControl(ctx, 'lineSpacing', '1.0');
        case 'lineOneAndHalf':
            return runRibbonControl(ctx, 'lineSpacing', '1.5');
        case 'lineDouble':
            return runRibbonControl(ctx, 'lineSpacing', '2.0');
        case 'indent':
            return runRibbonControl(ctx, 'increaseIndent');
        case 'outdent':
            return runRibbonControl(ctx, 'decreaseIndent');
        case 'normalText':
            return runRibbonControl(ctx, 'headingLevel', '0');
        case 'heading1':
            return runRibbonControl(ctx, 'headingLevel', '1');
        case 'heading2':
            return runRibbonControl(ctx, 'headingLevel', '2');
        case 'heading3':
            return runRibbonControl(ctx, 'headingLevel', '3');
        case 'bulletList':
            return runRibbonControl(ctx, 'bulletedList');
        case 'subscript':
        case 'superscript':
            return runRibbonControl(ctx, action);
        case 'allCaps':
            return runRibbonControl(ctx, 'changeCapitalization', 'upperCase');
        case 'doubleUnderline':
            if (ctx.readOnly) return;

            return ctx.underline.active && ctx.underline.style == 'double'
                ? ctx.removeUnderline()
                : ctx.applyUnderlineStyle('double', ctx.underline.color);
        case 'copyFormatting':
        case 'pasteFormatting':
            return runRibbonControl(ctx, action);
        case 'insertLink':
            return runRibbonControl(ctx, 'insertLink');
        case 'findReplace':
            return ctx.dialogs.findReplace();
        case 'comment':
            return ctx.readOnly ? undefined : ctx.addComment();
        case 'footnote':
            return runRibbonControl(ctx, 'insertFootnote');
    }
};
