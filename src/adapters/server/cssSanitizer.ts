import { tokenize, tokenTypes } from 'css-tree';

// Regex cannot decide what fetches: Chromium decodes CSS escapes before it decides a
// token is a url() function, so `u\72 l(https://host/x)` is a network request that no
// pattern matching on the literal text `url(` will ever see. Everything here therefore
// runs over spec tokens, and every name is unescaped before it is compared.

/** Functions that make the renderer fetch a subresource. */
const FETCHING_FUNCTIONS = new Set([
  'url',
  'src',
  'image',
  'image-set',
  '-webkit-image-set',
  'cross-fade',
  '-webkit-cross-fade',
]);

/** At-rules that make the renderer fetch a subresource. */
const FETCHING_AT_RULES = new Set(['import']);

/** Functions whose whole argument is one URL, so a data: URI can be kept as-is. */
const SINGLE_URL_FUNCTIONS = new Set(['url', 'src']);

const REPLACEMENT = 'none';

/**
 * Decodes CSS escape sequences in an identifier: `\<1-6 hex><ws?>` is a code point and
 * `\<char>` is that character literally. Mirrors CSS Syntax Level 3 §4.3.7 so names
 * compare the way the renderer reads them, not the way they were spelled.
 */
export function unescapeCssIdent(raw: string): string {
  let out = '';

  for (let i = 0; i < raw.length; i++) {
    if (raw[i] !== '\\') {
      out += raw[i];
      continue;
    }

    const hex = /^[0-9a-fA-F]{1,6}/.exec(raw.slice(i + 1));
    if (!hex) {
      // A backslash before anything else stands for that character itself.
      out += raw[i + 1] ?? '';
      i++;
      continue;
    }

    const code = parseInt(hex[0], 16);
    const surrogate = code >= 0xd800 && code <= 0xdfff;
    out += code === 0 || surrogate || code > 0x10ffff ? '�' : String.fromCodePoint(code);

    i += hex[0].length;
    // A single whitespace character after the hex digits is part of the escape.
    if (/[ \t\n\r\f]/.test(raw[i + 1] ?? '')) i++;
  }

  return out;
}

const identName = (token: string): string => unescapeCssIdent(token).toLowerCase();

/** `url(` -> `url`, `u\72 l(` -> `url`. */
const functionName = (token: string): string => identName(token.slice(0, -1));

/** `@import` -> `import`, `@\69 mport` -> `import`. */
const atRuleName = (token: string): string => identName(token.slice(1));

const stripQuotes = (value: string): string => {
  const trimmed = value.trim();
  const quoted = /^(['"])([\s\S]*)\1$/.exec(trimmed);
  return quoted ? quoted[2] : trimmed;
};

/** Inert references: data: URIs carry their own bytes, #fragment points inside the document. */
const isInertUrl = (value: string): boolean => {
  const trimmed = value.trim();
  return /^data:/i.test(trimmed) || trimmed.startsWith('#');
};

/** `url(data:…)` -> `data:…`, including the unterminated form Chromium also accepts. */
const urlTokenValue = (token: string): string => {
  const body = token.slice(token.indexOf('(') + 1);
  return unescapeCssIdent(body.endsWith(')') ? body.slice(0, -1) : body).trim();
};

interface Token {
  type: number;
  start: number;
  end: number;
}

const readTokens = (css: string): Token[] => {
  const tokens: Token[] = [];
  tokenize(css, (type, start, end) => tokens.push({ type, start, end }));
  return tokens;
};

/** Index just past the `)` closing the function that opens at `open`, honouring nesting. */
const endOfFunction = (tokens: Token[], open: number): number => {
  let depth = 0;

  for (let i = open; i < tokens.length; i++) {
    const { type } = tokens[i];
    if (type === tokenTypes.Function || type === tokenTypes.LeftParenthesis) depth++;
    else if (type === tokenTypes.RightParenthesis && --depth === 0) return i + 1;
  }

  return tokens.length; // Unterminated: everything after it belongs to it.
};

/**
 * Index just past the end of the at-rule starting at `at`: its `;`, or the `}` closing
 * its own block. A `}` at depth 0 closes an enclosing block instead, so it is left in
 * place — dropping it would unbalance the stylesheet around the at-rule we remove.
 */
const endOfAtRule = (tokens: Token[], at: number): number => {
  let depth = 0;

  for (let i = at + 1; i < tokens.length; i++) {
    const { type } = tokens[i];

    if (type === tokenTypes.LeftCurlyBracket) depth++;
    else if (type === tokenTypes.RightCurlyBracket) {
      if (depth === 0) return i;
      if (--depth === 0) return i + 1;
    } else if (type === tokenTypes.Semicolon && depth === 0) return i + 1;
  }

  return tokens.length;
};

export interface SanitizedCss {
  css: string;
  removed: number;
}

/**
 * Strips every construct that would make the renderer fetch a remote subresource,
 * keeping data: URIs. Text the sanitizer does not object to is copied through verbatim,
 * so surviving styles reach the renderer byte for byte.
 */
export function sanitizeCssUrls(css: string): SanitizedCss {
  const tokens = readTokens(css);
  let out = '';
  let removed = 0;
  let cursor = 0;

  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];
    const raw = css.slice(token.start, token.end);

    // Copy anything between tokens (css-tree emits them contiguously, but never
    // assume a gap is safe to drop).
    if (token.start > cursor) out += css.slice(cursor, token.start);
    cursor = token.end;

    if (token.type === tokenTypes.Url) {
      const keep = isInertUrl(urlTokenValue(raw));
      out += keep ? raw : REPLACEMENT;
      if (!keep) removed++;
      continue;
    }

    if (token.type === tokenTypes.BadUrl) {
      out += REPLACEMENT;
      removed++;
      continue;
    }

    if (token.type === tokenTypes.Function && FETCHING_FUNCTIONS.has(functionName(raw))) {
      const close = endOfFunction(tokens, i);
      const last = tokens[close - 1];
      const inner = css.slice(token.end, last.type === tokenTypes.RightParenthesis ? last.start : last.end);

      // An escaped `u\72 l(data:…)` still names a single URL, so it may keep its data:
      // URI. image-set() and friends can carry several, and a bare string in them
      // fetches too, so those go whole.
      const keep = SINGLE_URL_FUNCTIONS.has(functionName(raw)) && isInertUrl(stripQuotes(unescapeCssIdent(inner)));

      out += keep ? css.slice(token.start, last.end) : REPLACEMENT;
      if (!keep) removed++;

      cursor = last.end;
      i = close - 1;
      continue;
    }

    if (token.type === tokenTypes.AtKeyword && FETCHING_AT_RULES.has(atRuleName(raw))) {
      const end = endOfAtRule(tokens, i);
      removed++;
      cursor = tokens[end - 1].end;
      i = end - 1;
      continue;
    }

    out += raw;
  }

  return { css: out + css.slice(cursor), removed };
}
