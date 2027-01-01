/** Where the docs are served from. There is no fixed public address yet, so links use the current host. */
export const SITE_URL = typeof window === 'undefined' ? '' : window.location.origin;
export const HOME_SLUG = 'home';

const base = import.meta.env.BASE_URL;

/** Address of a docs page inside the site, e.g. `/word`. The first page is the home page. */
export const pagePath = (slug: string) => (slug === HOME_SLUG ? base : `${base}${slug}`);

/** The page a path points to. */
export function slugFromPath(pathname: string): string {
    const rest = pathname.startsWith(base) ? pathname.slice(base.length) : pathname;
    return rest.replace(/^\/+|\/+$/g, '').replace(/\.html$/, '') || HOME_SLUG;
}

/** Pages that were renamed when the docs moved from `#/page` links to their own addresses. */
const RENAMED: Record<string, string> = { start: 'getting-started' };

/** Links from before pages had their own address, e.g. `/#/word`. Returns the new address, or null. */
export function legacyTarget(hash: string): string | null {
    const match = /^#\/([^#?]*)(\?[^#]*)?(#.*)?$/.exec(hash);
    if (!match) return null;
    const slug = match[1].replace(/\/+$/, '') || HOME_SLUG;
    return `${pagePath(RENAMED[slug] ?? slug)}${match[2] ?? ''}${match[3] ?? ''}`;
}
