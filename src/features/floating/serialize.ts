// The floating layer's wire format.
import type { FloatingObject, FloatingTextBox } from './model';
import {
    DEFAULT_INSETS,
    DEFAULT_SECTION_ID,
    DEFAULT_TEXTBOX_STYLE,
    EMPTY_TEXTBOX_HTML,
    clampSize,
    newFloatingId,
    objectsIn,
} from './model';
import type { FloatingContainer } from './model';
import { emuToPx } from './units';

/** Marks one rendered floating object, and carries its record. */
export const FLOATING_MARKER_ATTR = 'data-kvmb-floating';

/** Carries the whole floating layer on the stored document's layout wrapper. */
export const FLOATING_ATTR = 'data-kvmb-floating-objects';

/** Names the region a rendered object belongs to, for renderers that split them. */
export const FLOATING_CONTAINER_ATTR = 'data-kvmb-floating-container';

const px = (value: number): string => `${Math.round(value * 100) / 100}px`;

const escapeAttr = (value: string): string =>
    value
        .replace(/&/g, '&amp;')
        .replace(/"/g, '&quot;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;');

const asNumber = (value: unknown, fallback: number): number =>
    typeof value == 'number' && Number.isFinite(value) ? value : fallback;

const asString = (value: unknown, fallback: string): string =>
    typeof value == 'string' ? value : fallback;

const asOneOf = <T extends string>(value: unknown, allowed: readonly T[], fallback: T): T =>
    allowed.includes(value as T) ? (value as T) : fallback;

/** One record out of whatever a document actually carried. */
export const reviveFloatingObject = (raw: unknown): FloatingTextBox | null => {
    if (!raw || typeof raw != 'object') return null;

    const source = raw as Record<string, unknown>;
    const style = (source.style ?? {}) as Record<string, unknown>;
    const border = (style.border ?? {}) as Record<string, unknown>;
    const insets = (style.insets ?? {}) as Record<string, unknown>;

    return clampSize({
        id: asString(source.id, '') || newFloatingId(),
        type: 'textBox',
        containerType: asOneOf(
            source.containerType,
            ['body', 'header', 'footer'] as const,
            'header'
        ),
        sectionId: asString(source.sectionId, DEFAULT_SECTION_ID),
        anchorId: typeof source.anchorId == 'string' ? source.anchorId : null,
        relativeTo: asOneOf(
            source.relativeTo,
            ['page', 'margin', 'paragraph'] as const,
            'page'
        ),
        x: asNumber(source.x, 0),
        y: asNumber(source.y, 0),
        width: asNumber(source.width, 0),
        height: asNumber(source.height, 0),
        rotation: asNumber(source.rotation, 0),
        zIndex: asNumber(source.zIndex, 0),
        wrapMode: asOneOf(
            source.wrapMode,
            ['none', 'square', 'topAndBottom', 'behind', 'inFront'] as const,
            'none'
        ),
        textHtml: asString(source.textHtml, EMPTY_TEXTBOX_HTML),
        style: {
            fill: asString(style.fill, DEFAULT_TEXTBOX_STYLE.fill),
            border: {
                color: asString(border.color, DEFAULT_TEXTBOX_STYLE.border.color),
                width: asNumber(border.width, DEFAULT_TEXTBOX_STYLE.border.width),
                style: asOneOf(
                    border.style,
                    ['solid', 'dashed', 'dotted'] as const,
                    DEFAULT_TEXTBOX_STYLE.border.style
                ),
            },
            insets: {
                top: asNumber(insets.top, DEFAULT_INSETS.top),
                right: asNumber(insets.right, DEFAULT_INSETS.right),
                bottom: asNumber(insets.bottom, DEFAULT_INSETS.bottom),
                left: asNumber(insets.left, DEFAULT_INSETS.left),
            },
            verticalAlign: asOneOf(
                style.verticalAlign,
                ['top', 'center', 'bottom'] as const,
                DEFAULT_TEXTBOX_STYLE.verticalAlign
            ),
        },
        locked: source.locked === true,
        ...(source.kind == 'picture' ? { kind: 'picture' as const } : {}),
        ...(typeof source.runningRule == 'string' && source.runningRule
            ? { runningRule: source.runningRule }
            : {}),
    });
};

/** The whole layer, for the stored document's wrapper attribute. */
export const serializeFloatingObjects = (
    objects: readonly FloatingObject[]
): Record<string, string> =>
    objects.length ? { [FLOATING_ATTR]: JSON.stringify(objects) } : {};

export const parseFloatingObjects = (source: Element | null): FloatingObject[] => {
    const raw = source?.getAttribute(FLOATING_ATTR);
    if (!raw) return [];

    try {
        const parsed: unknown = JSON.parse(raw);
        if (!Array.isArray(parsed)) return [];

        return parsed
            .map(reviveFloatingObject)
            .filter((object): object is FloatingTextBox => object != null);
    } catch {
        return [];
    }
};

/** The CSS that puts a box where the model says it is. */
export const floatingBoxStyle = (object: FloatingObject): string => {
    const { style } = object;
    const declarations = [
        'position:absolute',
        'box-sizing:border-box',
        `left:${px(emuToPx(object.x))}`,
        `top:${px(emuToPx(object.y))}`,
        `width:${px(emuToPx(object.width))}`,
        `height:${px(emuToPx(object.height))}`,
        `padding:${px(emuToPx(style.insets.top))} ${px(emuToPx(style.insets.right))} ` +
            `${px(emuToPx(style.insets.bottom))} ${px(emuToPx(style.insets.left))}`,
        'overflow:hidden',
        `z-index:${object.zIndex}`,
    ];

    if (style.fill) declarations.push(`background-color:${style.fill}`);

    declarations.push(
        style.border.color
            ? `border:${style.border.width}pt ${style.border.style} ${style.border.color}`
            : 'border:0'
    );

    if (object.rotation) {
        declarations.push(`transform:rotate(${object.rotation / 60000}deg)`);
    }

    if (style.verticalAlign != 'top') {
        declarations.push(
            'display:flex',
            'flex-direction:column',
            `justify-content:${style.verticalAlign == 'center' ? 'center' : 'flex-end'}`
        );
    }

    return declarations.join(';');
};

/** One object as the markup every renderer receives. */
export const renderFloatingObject = (object: FloatingObject): string =>
    `<div ${FLOATING_MARKER_ATTR}="${escapeAttr(JSON.stringify(object))}" ` +
    `${FLOATING_CONTAINER_ATTR}="${object.containerType}" ` +
    `style="${escapeAttr(floatingBoxStyle(object))}">${object.textHtml}</div>`;

/** Every object owned by one region, painted back to front. */
export const renderFloatingLayer = (
    objects: readonly FloatingObject[],
    container: FloatingContainer,
    rule: string | null = null
): string =>
    objectsIn(objects, container, rule)
        .slice()
        .sort((left, right) => left.zIndex - right.zIndex)
        .map(renderFloatingObject)
        .join('');
