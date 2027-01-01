// A Save/Apply button that shows a spinner and progress text ("Saving…")
// while an async action runs, and disables itself — reporting `aria-busy` —
// so a double-click or a repeated Enter can't fire the action twice.
//
// Used everywhere a click triggers a save or an apply: the Section editor,
// the Template Master editor's top bar, and the Watermark, Background and
// Page Borders dialogs. One component so all of them look and behave the
// same, rather than five hand-rolled spinners.
import { useLayoutEffect, useRef, useState } from 'react';
import { Button, Loader } from '@mantine/core';
import type { ButtonProps } from '@mantine/core';

export interface LoadingButtonProps
    extends Omit<ButtonProps, 'children' | 'loading'>,
        Omit<React.ComponentPropsWithoutRef<'button'>, 'children' | 'style' | 'color' | 'disabled'> {
    /** True while the action this button triggers is in flight. */
    loading: boolean;
    /** Replaces the label while loading, e.g. "Saving…". */
    loadingText: string;
    children: React.ReactNode;
    disabled?: boolean;
}

const MEASURE_WRAPPER_STYLE: React.CSSProperties = {
    position: 'absolute',
    visibility: 'hidden',
    height: 0,
    overflow: 'hidden',
    pointerEvents: 'none',
    whiteSpace: 'nowrap',
};

export const LoadingButton = ({
    loading,
    loadingText,
    children,
    disabled,
    variant,
    style,
    ...rest
}: LoadingButtonProps) => {
    // Pre-measures both the idle and loading labels off-screen, so the first
    // time this button ever loads is not the first time its width is known —
    // the visible button is never narrower than either variant, in either
    // direction, from its very first render.
    const idleRef = useRef<HTMLButtonElement>(null);
    const loadingRef = useRef<HTMLButtonElement>(null);
    const [minWidth, setMinWidth] = useState<number>();

    // Reads the just-rendered off-screen twins' layout boxes, which is the
    // external system (the DOM) the set-state-in-effect rule cannot see —
    // there is no way to know a label's rendered width before the browser
    // has laid it out.
    useLayoutEffect(() => {
        const idleWidth = idleRef.current?.getBoundingClientRect().width ?? 0;
        const loadingWidth = loadingRef.current?.getBoundingClientRect().width ?? 0;
        const widest = Math.max(idleWidth, loadingWidth);

        if (widest) {
            // eslint-disable-next-line react-hooks/set-state-in-effect -- see above
            setMinWidth(widest);
        }
    }, [children, loadingText, variant, rest.size, rest.leftSection, rest.rightSection]);

    // Mantine's own Button `loading` prop hides the label and centers a
    // spinner over it; the spec wants the spinner beside a visible progress
    // label instead, so the spinner is wired in by hand as a leftSection.
    const isFilled = (variant ?? 'filled') == 'filled';
    const spinner = <Loader size={16} color={isFilled ? 'white' : undefined} />;

    return (
        <>
            <div aria-hidden="true" style={MEASURE_WRAPPER_STYLE}>
                <Button ref={idleRef} variant={variant} tabIndex={-1} {...rest}>
                    {children}
                </Button>
                <Button ref={loadingRef} variant={variant} tabIndex={-1} {...rest} leftSection={spinner}>
                    {loadingText}
                </Button>
            </div>
            <Button
                {...rest}
                variant={variant}
                disabled={disabled || loading}
                aria-busy={loading || undefined}
                aria-live="polite"
                leftSection={loading ? spinner : rest.leftSection}
                style={{ ...style, minWidth }}
            >
                {loading ? loadingText : children}
            </Button>
        </>
    );
};
