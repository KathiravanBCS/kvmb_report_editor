/** Removes active content and unsafe URLs before the converter walks the markup. */
export interface ConversionWarning {
    type: 'REMOVED_ELEMENT' | 'REMOVED_ATTRIBUTE' | 'BLOCKED_URL';
    detail: string;
}

const FORBIDDEN_TAGS =
    'script,iframe,object,embed,form,input,button,select,textarea,applet,base,meta,link,noscript,frame,frameset';
const URL_ATTRS = new Set(['href', 'src', 'xlink:href']);
const SAFE_SCHEMES = new Set(['http:', 'https:', 'mailto:', 'tel:', 'blob:']);

const isSafeUrl = (value: string, attr: string): boolean => {
    if (attr == 'src' && /^data:image\//i.test(value)) return true;

    try {
        return SAFE_SCHEMES.has(new URL(value, 'https://placeholder.invalid').protocol);
    } catch {
        return false;
    }
};

export const sanitizeForWord = (root: Element, warnings: ConversionWarning[] = []): ConversionWarning[] => {
    for (const element of Array.from(root.querySelectorAll(FORBIDDEN_TAGS))) {
        element.remove();
        warnings.push({ type: 'REMOVED_ELEMENT', detail: `<${element.tagName.toLowerCase()}> removed` });
    }

    for (const element of Array.from(root.querySelectorAll('*'))) {
        for (const { name, value } of Array.from(element.attributes)) {
            const attr = name.toLowerCase();

            if (attr.startsWith('on')) {
                element.removeAttribute(name);
                warnings.push({ type: 'REMOVED_ATTRIBUTE', detail: `${attr} handler removed` });
            } else if (URL_ATTRS.has(attr) && !isSafeUrl(value.trim(), attr)) {
                element.removeAttribute(name);
                warnings.push({ type: 'BLOCKED_URL', detail: `unsafe ${attr} removed` });
            }
        }
    }

    return warnings;
};
