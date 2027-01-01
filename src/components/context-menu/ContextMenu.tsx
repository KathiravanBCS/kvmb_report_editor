// Word-style right click: a small floating formatting toolbar sitting just
// above the cursor, with the usual Cut/Copy/Paste (+ link/comment/table)
// context menu docked directly under it. Both are built from the same
// RibbonItem model as the ribbon itself (see controls.tsx), so a control
// added there is available here for free if it's picked into the lists below.
//
// The toolbar is its own Portal rather than a child of <Menu>: Mantine's Menu
// treats any click outside Menu.Dropdown as an outside click and closes
// itself — on mousedown, before the click's own onClick runs — so a toolbar
// button living outside Menu.Dropdown would close the menu instead of
// toggling bold/italic/etc. Menu's own outside-click handling is disabled
// below and replaced with one check that recognises both halves as "inside".
import React from 'react';
import { Menu, Paper, Portal } from '@mantine/core';
import type { ContentModelFormatState } from 'roosterjs-content-model-types';

import { OverflowEntry, RibbonItemView } from '../ribbon/Ribbon';
import type { RibbonContext, RibbonItem } from '../../core/editor.types';

export interface ContextMenuState {
    x: number;
    y: number;
}

const MENU_WIDTH = 220;

export const ContextMenu = ({
    state,
    onClose,
    toolbarItems,
    menuItems,
    context,
    formatState,
}: {
    state: ContextMenuState | null;
    onClose: () => void;
    toolbarItems: RibbonItem[];
    menuItems: RibbonItem[];
    context: RibbonContext | null;
    formatState: ContentModelFormatState;
}) => {
    const toolbarRef = React.useRef<HTMLDivElement | null>(null);
    const dropdownRef = React.useRef<HTMLDivElement | null>(null);

    React.useEffect(() => {
        if (!state) return;

        const onPointerDown = (event: MouseEvent) => {
            const target = event.target as Element | null;
            if (toolbarRef.current?.contains(target) || dropdownRef.current?.contains(target)) return;

            // The font-size combo and the color pickers open their own nested
            // Menu/Popover, which — like this one — render into Mantine's
            // shared portal root rather than under toolbarRef, so a plain
            // ref.contains() misses them. Anything under a Mantine portal
            // (data-portal, set by every Popover/Menu dropdown) counts as
            // "inside" too; only a click that reaches neither region closes this.
            if (target?.closest('[data-portal]')) return;

            onClose();
        };

        // Capture phase, so this always sees the event first regardless of
        // what a clicked element's own handlers do further down the line.
        document.addEventListener('mousedown', onPointerDown, true);
        return () => document.removeEventListener('mousedown', onPointerDown, true);
    }, [state, onClose]);

    if (!state) return null;

    // Clamped so the menu opens fully on screen from a click near an edge,
    // same allowance either side for the toolbar sitting above it.
    const left = Math.min(state.x, window.innerWidth - MENU_WIDTH - 8);
    const top = Math.min(state.y, window.innerHeight - 40);

    return (
        <>
            <Portal>
                <Paper
                    ref={toolbarRef}
                    shadow="md"
                    radius="md"
                    className="kvmb-ae-mini-toolbar"
                    style={{ position: 'fixed', left, top: top - 42, zIndex: 301 }}
                    // Keeps the editor's selection alive through the click, same as
                    // the ribbon itself — without this, the mousedown blurs the
                    // content-editable first and Bold/Italic apply to nothing.
                    onMouseDown={(event) => event.preventDefault()}
                >
                    {toolbarItems.map((item) => (
                        <RibbonItemView
                            key={item.key}
                            item={item}
                            context={context}
                            formatState={formatState}
                        />
                    ))}
                </Paper>
            </Portal>

            <Menu
                opened
                onClose={onClose}
                closeOnClickOutside={false}
                withinPortal
                shadow="md"
                width={MENU_WIDTH}
                position="bottom-start"
                offset={0}
                trapFocus={false}
            >
                <Menu.Target>
                    <div
                        // 0×0 anchor placed at the click point; the menu positions off it.
                        style={{ position: 'fixed', left, top, width: 0, height: 0 }}
                    />
                </Menu.Target>

                <Menu.Dropdown ref={dropdownRef} onMouseDown={(event) => event.preventDefault()}>
                    {menuItems.map((item) => (
                        <OverflowEntry
                            key={item.key}
                            item={item}
                            context={context}
                            formatState={formatState}
                        />
                    ))}
                </Menu.Dropdown>
            </Menu>
        </>
    );
};
