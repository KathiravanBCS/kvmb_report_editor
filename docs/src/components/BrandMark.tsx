/** The KVMB mark: the K centred on a rounded deep-blue tile, so it reads the same on light and dark backgrounds. */
export function BrandMark() {
    return (
        <svg viewBox="0 0 132 132" className="docs-brand-mark" aria-hidden="true">
            <rect width="132" height="132" rx="30" fill="#142d52" />
            <g transform="translate(27 27)">
                <path fill="#fff" d="M0 0h21v20.5l-21 21zM0 50 50 0h28L0 78z" />
                <path fill="#f4b544" d="M44 44 78 78H51L30.5 57.5z" />
            </g>
        </svg>
    );
}
