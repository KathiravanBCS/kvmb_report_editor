/*
 * A variable placeholder such as {{kvmb_client_short_name}} is one unbreakable word, so in a narrow
 * cell the browser splits it at the last character that fits and strands a lone "}". A <wbr> after each
 * underscore lets it wrap at the underscores instead. The hint is a view aid: it is added to the HTML
 * the editor loads and removed from every HTML the editor hands out, so stored content never carries it.
 */

const TOKEN = /\{\{[A-Za-z0-9_]+\}\}/g;
const HINTED_TOKEN = /\{\{[^{}<>]*(?:<wbr>[^{}<>]*)*\}\}/g;

/** Text between tags only, so an attribute that happens to hold a placeholder is left alone. */
export const addVariableWrapHints = (html: string): string =>
    html && html.indexOf('{{') >= 0
        ? html.replace(/>([^<]*)</g, (whole, text: string) =>
              text.indexOf('{{') < 0
                  ? whole
                  : `>${text.replace(TOKEN, (token) => token.replace(/_/g, '_<wbr>'))}<`
          )
        : html;

export const stripVariableWrapHints = (html: string): string =>
    html && html.indexOf('<wbr>') >= 0 ? html.replace(HINTED_TOKEN, (token) => token.replace(/<wbr>/g, '')) : html;
