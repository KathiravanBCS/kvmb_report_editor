/**
 * css-engine.js
 * Lightweight CSS engine: parses stylesheet text, resolves selectors with
 * specificity + cascade order, and computes inherited styles for any element.
 *
 * Supported selector syntax (covers ~95% of real-world HTML/CKEditor output):
 *   tag   .class   #id   [attr]  [attr=val]  [attr~=val]  [attr|=val]
 *   tag.class   tag#id   tag[attr]
 *   Combinators: descendant (space), child (>), adjacent (+), sibling (~)
 *   Pseudo-classes: :first-child :last-child :nth-child(n) :not(sel)
 *   Pseudo-elements (::before / ::after) never match the element itself; read
 *     them with getPseudoStyle, and resolve their counters with computeCounterState
 *
 * Usage:
 *   const { CSSEngine } = require('./css-engine.js');
 *   const engine = new CSSEngine();
 *   engine.addSheet(cssText);          // call once per stylesheet
 *   const styles = engine.getComputedStyle(element);  // returns plain object
 */

// ─── Specificity ──────────────────────────────────────────────────────────────
// [ids, classes+attrs+pseudo-classes, tags+pseudo-elements] → compared
// lexicographically, per Selectors Level 4 §17.

// Written with a single colon for legacy reasons, but still pseudo-elements.
const LEGACY_PSEUDO_ELEMENTS = new Set(['before', 'after', 'first-line', 'first-letter']);

// Pseudo-classes that weigh as much as their most specific argument, not as a class.
const ARGUMENT_PSEUDOS = new Set(['not', 'is', 'has', 'matches', '-webkit-any', '-moz-any']);

// One identifier, CSS escapes included (`.md\:flex`, `.\31 0`).
const IDENT    = String.raw`(?:[\w-]|\\[0-9a-fA-F]{1,6}\s?|\\[^0-9a-fA-F\n])+`;
const ID_RE    = new RegExp(`#${IDENT}`, 'g');
const CLASS_RE = new RegExp(`\\.${IDENT}`, 'g');
const TYPE_RE  = new RegExp(`(?:^|[\\s>+~])${IDENT}`, 'g');

function specificity(selector) {
  const spec = [0, 0, 0];
  const add  = (s) => { spec[0] += s[0]; spec[1] += s[1]; spec[2] += s[2]; };

  // Attribute selectors and pseudos are scored while scanning and left out of
  // `rest`, so what remains is plain ids, classes and type selectors. Attribute
  // values are skipped whole: `[href="#top"]` is not an id selector.
  let rest = '';
  for (let i = 0; i < selector.length; i++) {
    const ch = selector[i];

    if (ch === '\\') {                       // escaped char belongs to an identifier
      rest += ch + (selector[i + 1] ?? '');
      i++;
    } else if (ch === '[') {
      spec[1]++;
      i = findClosing(selector, i);
    } else if (ch === ':') {
      const element   = selector[i + 1] === ':';
      const nameStart = i + (element ? 2 : 1);
      const name      = /^[\w-]*/.exec(selector.slice(nameStart))[0].toLowerCase();
      let end = nameStart + name.length;     // just past the pseudo, argument included
      let arg = '';
      if (selector[end] === '(') {
        const close = findClosing(selector, end);
        arg = selector.slice(end + 1, close);
        end = close + 1;
      }
      i = end - 1;

      if (element || LEGACY_PSEUDO_ELEMENTS.has(name)) spec[2]++;
      else if (ARGUMENT_PSEUDOS.has(name))           add(maxSpecificity(arg));
      else if (name !== 'where') {                   // :where() always weighs zero
        spec[1]++;
        // :nth-child(An+B of S) also carries the weight of S.
        const of = /^nth(-last)?-child$/.test(name) && /\sof\s+([\s\S]+)$/i.exec(arg);
        if (of) add(maxSpecificity(of[1]));
      }
    } else {
      rest += ch;
    }
  }

  const ids     = rest.match(ID_RE) || [];
  const classes = rest.match(CLASS_RE) || [];
  // Strip ids and classes before looking for type selectors, so the space that
  // ends a hex escape (`.\31 0`) is not mistaken for a descendant combinator.
  const types   = rest.replace(ID_RE, '').replace(CLASS_RE, '').match(TYPE_RE) || [];

  spec[0] += ids.length;
  spec[1] += classes.length;
  spec[2] += types.length;                   // `*` is not an identifier, so never counted
  return spec;
}

/** Weight of the most specific selector in a comma-separated list. */
function maxSpecificity(list) {
  return splitTopLevel(list).reduce((best, sel) => {
    const s = specificity(sel);
    return compareSpec(s, best) > 0 ? s : best;
  }, [0, 0, 0]);
}

/** Split on commas that are not inside brackets, parens or strings. */
function splitTopLevel(list) {
  const out = [];
  let start = 0;
  for (let i = 0; i < list.length; i++) {
    const ch = list[i];
    if (ch === '\\') i++;
    else if (ch === '(' || ch === '[') i = findClosing(list, i);
    else if (ch === ',') { out.push(list.slice(start, i)); start = i + 1; }
  }
  out.push(list.slice(start));
  return out.map(s => s.trim()).filter(Boolean);
}

/**
 * Index of the bracket closing the `(` or `[` at `open`, skipping strings,
 * escapes and nested brackets. Unterminated input runs to the end.
 */
function findClosing(s, open) {
  const pairs = { '(': ')', '[': ']' };
  const stack = [];
  for (let i = open; i < s.length; i++) {
    const ch = s[i];
    if (ch === '\\') { i++; continue; }
    if (ch === '"' || ch === "'") {
      for (i++; i < s.length && s[i] !== ch; i++) if (s[i] === '\\') i++;
      continue;
    }
    if (pairs[ch]) stack.push(pairs[ch]);
    else if (ch === stack[stack.length - 1]) {
      stack.pop();
      if (!stack.length) return i;
    }
  }
  return s.length - 1;
}

function compareSpec(a, b) {
  for (let i = 0; i < 3; i++) {
    if (a[i] !== b[i]) return a[i] - b[i];
  }
  return 0;
}

// ─── CSS tokeniser / parser ───────────────────────────────────────────────────

/**
 * Parse a CSS text string into an array of rules:
 *   { selectors: string[], declarations: { prop: string, value: string }[], order: number }
 *
 * Handles:
 *  - Single-line and block comments
 *  - @media / @supports / @keyframes blocks (contents kept if @media, others skipped)
 *  - Nested braces inside @rules
 *  - Shorthand `border` etc. (passed through as-is; resolved later)
 */
function parseCSS(cssText) {
  const rules = [];

  // Strip comments
  const text = cssText.replace(/\/\*[\s\S]*?\*\//g, '');

  let i = 0, order = 0;

  while (i < text.length) {
    // Skip whitespace
    while (i < text.length && /\s/.test(text[i])) i++;
    if (i >= text.length) break;

    // @rule
    if (text[i] === '@') {
      const atEnd = text.indexOf('{', i);
      if (atEnd === -1) { i = text.length; break; }
      const atRule = text.slice(i, atEnd).trim().toLowerCase();
      i = atEnd + 1;

      // For @media / @supports: recurse into their contents
      if (atRule.startsWith('@media') || atRule.startsWith('@supports')) {
        const inner = extractBlock(text, i - 1); // i-1 = position of '{'
        const innerRules = parseCSS(inner.content);
        // Offset order so inner rules come after the @rule keyword
        innerRules.forEach(r => { r.order += order; rules.push(r); });
        order += innerRules.length + 1;
        i = inner.end + 1;
      } else {
        // @keyframes, @font-face, @charset, etc. — skip the block
        const inner = extractBlock(text, i - 1);
        i = inner.end + 1;
      }
      continue;
    }

    // Normal rule: read selector(s) up to '{'
    const braceStart = text.indexOf('{', i);
    if (braceStart === -1) break;

    const selectorText = text.slice(i, braceStart).trim();
    i = braceStart;

    const block = extractBlock(text, i);
    i = block.end + 1;

    if (!selectorText) continue;

    // Pseudo-element rules (::before / ::after) are kept: they never style the
    // element itself (matchesSimple rejects them), but getPseudoStyle reads them
    // to recover generated content — which is where the templates keep every
    // clause number. Dropping them here is what made those numbers vanish.
    const selectors = selectorText
      .split(',')
      .map(s => s.trim())
      .filter(Boolean);

    if (!selectors.length) continue;

    const declarations = parseDeclarations(block.content);
    if (declarations.length) {
      rules.push({ selectors, declarations, order: order++ });
    }
  }

  return rules;
}

/** Extract the content between matching braces starting at position pos (which must be '{') */
function extractBlock(text, pos) {
  let depth = 0, i = pos;
  const start = pos + 1;
  while (i < text.length) {
    if (text[i] === '{') depth++;
    else if (text[i] === '}') { depth--; if (depth === 0) return { content: text.slice(start, i), end: i }; }
    i++;
  }
  return { content: text.slice(start), end: text.length };
}

/** Parse "prop: value; prop: value" declarations into an array */
function parseDeclarations(block) {
  const decls = [];
  // Split on ';' but not inside parentheses (e.g. rgb(...), url(...))
  const parts = splitDeclarations(block);
  parts.forEach(part => {
    const colon = part.indexOf(':');
    if (colon === -1) return;
    const prop  = part.slice(0, colon).trim().toLowerCase();
    const value = part.slice(colon + 1).replace(/!important\s*$/, '').trim();
    const important = /!important/.test(part);
    if (prop && value) decls.push({ prop, value, important });
  });
  return decls;
}

function splitDeclarations(text) {
  const parts = [];
  let depth = 0, start = 0;
  for (let i = 0; i < text.length; i++) {
    if (text[i] === '(' ) depth++;
    if (text[i] === ')' ) depth--;
    if (text[i] === ';' && depth === 0) {
      parts.push(text.slice(start, i).trim());
      start = i + 1;
    }
  }
  if (start < text.length) parts.push(text.slice(start).trim());
  return parts.filter(Boolean);
}

// ─── Selector matching ────────────────────────────────────────────────────────

/**
 * Test whether a single (non-compound) selector token matches an element.
 * Handles: tag, .class, #id, [attr], [attr=val], [attr~=val], [attr|=val],
 *          :first-child, :last-child, :nth-child(n), :not(sel)
 */
function matchesSimple(el, token) {
  if (!el || el.nodeType !== 1) return false;
  token = token.trim();
  if (!token || token === '*') return true;

  // Split compound selector: div.foo#bar[attr]:pseudo
  // We parse character by character to avoid regex ambiguity
  let i = 0;
  while (i < token.length) {
    const ch = token[i];

    if (ch === '#') {
      // ID
      const end = nextSpecialPos(token, i + 1);
      const id  = token.slice(i + 1, end);
      if (el.id !== id) return false;
      i = end;

    } else if (ch === '.') {
      // Class
      const end = nextSpecialPos(token, i + 1);
      const cls = token.slice(i + 1, end);
      if (!el.classList.contains(cls)) return false;
      i = end;

    } else if (ch === '[') {
      // Attribute selector
      const close = token.indexOf(']', i);
      const expr  = token.slice(i + 1, close);
      if (!matchAttr(el, expr)) return false;
      i = close + 1;

    } else if (ch === ':') {
      // Pseudo-element (`::before`, `::after`): the rule styles the generated
      // box, never the element that owns it, so it must not match here — the
      // width/height on a `li::before` bullet is not the width of the <li>.
      // getPseudoStyle matches the part before the pseudo instead.
      if (token[i + 1] === ':') return false;
      // Pseudo-class
      const end   = findPseudoEnd(token, i + 1);
      const pseudo = token.slice(i + 1, end).toLowerCase();
      if (!matchPseudo(el, pseudo)) return false;
      i = end;

    } else {
      // Tag name (must be at start)
      const end  = nextSpecialPos(token, i);
      const tag  = token.slice(i, end).toLowerCase();
      if (tag && tag !== '*' && el.tagName.toLowerCase() !== tag) return false;
      i = end;
    }
  }
  return true;
}

function nextSpecialPos(s, start) {
  for (let i = start; i < s.length; i++) {
    if (['#', '.', '[', ':'].includes(s[i])) return i;
  }
  return s.length;
}

function findPseudoEnd(s, start) {
  if (s[start] === '(') {
    let depth = 0;
    for (let i = start; i < s.length; i++) {
      if (s[i] === '(') depth++;
      if (s[i] === ')') { depth--; if (!depth) return i + 1; }
    }
  }
  return nextSpecialPos(s, start);
}

function matchAttr(el, expr) {
  const opMatch = expr.match(/^([\w-]+)\s*([~|^$*]?=)\s*["']?([^"'\]]*)["']?$/);
  if (!opMatch) {
    // [attr] — presence check
    return el.hasAttribute(expr.trim());
  }
  const [, attr, op, val] = opMatch;
  const actual = el.getAttribute(attr) || '';
  if (op === '=')  return actual === val;
  if (op === '~=') return actual.split(/\s+/).includes(val);
  if (op === '|=') return actual === val || actual.startsWith(val + '-');
  if (op === '^=') return actual.startsWith(val);
  if (op === '$=') return actual.endsWith(val);
  if (op === '*=') return actual.includes(val);
  return false;
}

function matchPseudo(el, pseudo) {
  if (pseudo === 'first-child') return el === el.parentElement?.firstElementChild;
  if (pseudo === 'last-child')  return el === el.parentElement?.lastElementChild;
  if (pseudo === 'only-child')  return el.parentElement?.children.length === 1;
  if (pseudo.startsWith('nth-child(')) {
    const arg = pseudo.slice(10, -1).trim();
    return nthChild(el, arg);
  }
  if (pseudo.startsWith('not(')) {
    const inner = pseudo.slice(4, -1).trim();
    return !matchesSimple(el, inner);
  }
  if (pseudo === 'first-of-type') return el === firstOfType(el);
  if (pseudo === 'last-of-type')  return el === lastOfType(el);
  // Ignore :hover, :focus, :active, :visited etc. (stateful — assume false)
  return false;
}

function nthChild(el, arg) {
  const siblings = [...(el.parentElement?.children || [])];
  const idx      = siblings.indexOf(el) + 1; // 1-based
  if (arg === 'odd')  return idx % 2 === 1;
  if (arg === 'even') return idx % 2 === 0;
  const anb = arg.match(/^(-?\d*)?n([+-]\d+)?$/);
  if (anb) {
    const a = anb[1] === '' || anb[1] === undefined ? 1 : anb[1] === '-' ? -1 : parseInt(anb[1]);
    const b = anb[2] ? parseInt(anb[2]) : 0;
    if (a === 0) return idx === b;
    return (idx - b) % a === 0 && (idx - b) / a >= 0;
  }
  return idx === parseInt(arg);
}

function firstOfType(el) {
  const tag = el.tagName;
  return [...el.parentElement.children].find(c => c.tagName === tag);
}
function lastOfType(el) {
  const tag = el.tagName;
  return [...el.parentElement.children].reverse().find(c => c.tagName === tag);
}

/**
 * Test whether a full CSS selector (possibly with combinators) matches an element.
 */
function matchesSelector(el, selector) {
  // Use native matches() when available and selector is simple enough
  try {
    return el.matches(selector);
  } catch (_) {
    // Fall back to manual matching for unsupported selectors
  }

  // Split on combinators, right to left
  // Tokenise: we need to split on ' ', '>', '+', '~' respecting parens/brackets
  const parts = tokeniseSelectorParts(selector);
  return matchParts(el, parts, parts.length - 1);
}

function tokeniseSelectorParts(selector) {
  const parts = [];
  let cur = '', i = 0;
  while (i < selector.length) {
    const ch = selector[i];
    if (ch === '(' || ch === '[') {
      let depth = 1, j = i + 1;
      while (j < selector.length && depth > 0) {
        if (selector[j] === '(' || selector[j] === '[') depth++;
        if (selector[j] === ')' || selector[j] === ']') depth--;
        j++;
      }
      cur += selector.slice(i, j);
      i = j;
      continue;
    }
    if (/[\s>+~]/.test(ch)) {
      // Consume the whole separator run in one go. `a > b` is three characters
      // of separator, and taking them one at a time turned the ">" into a token
      // of its own — so every child combinator written with spaces around it
      // (`.el-section > .el-no`) failed to match.
      let j = i, combinator = ' ';
      while (j < selector.length && /[\s>+~]/.test(selector[j])) {
        if (!/\s/.test(selector[j])) combinator = selector[j];
        j++;
      }
      if (cur.trim()) { parts.push({ token: cur.trim(), combinator }); cur = ''; }
      i = j;
      continue;
    }
    cur += ch;
    i++;
  }
  if (cur.trim()) parts.push({ token: cur.trim(), combinator: null });
  return parts;
}

function matchParts(el, parts, idx) {
  if (idx < 0) return true;
  const { token, combinator } = parts[idx];
  if (!matchesSimple(el, token)) return false;
  if (idx === 0) return true;

  const prevCombinator = parts[idx - 1].combinator ?? ' ';

  if (prevCombinator === '>') {
    return el.parentElement ? matchParts(el.parentElement, parts, idx - 1) : false;
  }
  if (prevCombinator === ' ') {
    let ancestor = el.parentElement;
    while (ancestor) {
      if (matchParts(ancestor, parts, idx - 1)) return true;
      ancestor = ancestor.parentElement;
    }
    return false;
  }
  if (prevCombinator === '+') {
    const prev = el.previousElementSibling;
    return prev ? matchParts(prev, parts, idx - 1) : false;
  }
  if (prevCombinator === '~') {
    let sib = el.previousElementSibling;
    while (sib) {
      if (matchParts(sib, parts, idx - 1)) return true;
      sib = sib.previousElementSibling;
    }
    return false;
  }
  return false;
}

// ─── CSS inheritance ──────────────────────────────────────────────────────────

/**
 * CSS properties that inherit by default.
 * https://www.w3.org/TR/CSS22/propidx.html
 */
const INHERITED_PROPS = new Set([
  'color', 'font', 'font-family', 'font-size', 'font-style', 'font-variant', 'font-variant-caps',
  'font-weight', 'font-stretch', 'line-height', 'letter-spacing', 'word-spacing',
  'text-align', 'text-indent', 'text-transform', 'text-decoration', 'text-shadow',
  'white-space', 'direction', 'visibility', 'cursor',
  'list-style', 'list-style-type', 'list-style-position', 'list-style-image',
  'border-collapse', 'border-spacing', 'caption-side',
  'empty-cells', 'quotes',
]);

// ─── CSS shorthand expansion ──────────────────────────────────────────────────

const CAPS_KEYWORDS = ['all-small-caps', 'small-caps', 'all-petite-caps', 'petite-caps', 'unicase', 'titling-caps'];

/**
 * The font-variant-caps value a `font-variant` / `font` shorthand sets. A
 * shorthand resets every sub-property it does not name, so a value with no caps
 * keyword (`normal`, `none`, `tabular-nums`, `12px Arial`) means `normal`.
 */
function capsFromFontVariant(value) {
  const tokens = String(value).toLowerCase().split(/\s+/);
  return CAPS_KEYWORDS.find(k => tokens.includes(k)) || 'normal';
}

/**
 * Expand common shorthand properties into their longhands so that each
 * longhand property can be independently looked up later.
 */
function expandShorthands(declarations) {
  const out = [];

  declarations.forEach(({ prop, value, important }) => {
    const add = (p, v) => out.push({ prop: p, value: v, important });

    switch (prop) {
      case 'font': {
        // font: [style] [variant] [weight] [size[/line-height]] family
        const parts    = value.split(/\s+/);
        const slashIdx = value.indexOf('/');
        if (slashIdx !== -1) {
          const sizePart = value.slice(0, slashIdx).trim().split(/\s+/).pop();
          const lhPart   = value.slice(slashIdx + 1).trim().split(/\s+/)[0];
          add('font-size',   sizePart);
          add('line-height', lhPart);
        }
        parts.forEach(p => {
          if (['italic','oblique'].includes(p))            add('font-style',  p);
          else if (['bold','bolder','lighter'].includes(p) || /^\d+$/.test(p)) add('font-weight', p);
          else if (/^\d/.test(p) && !slashIdx)             add('font-size',   p);
        });
        // The `font` shorthand resets font-variant-caps; only the CSS 2.1 `small-caps`
        // keyword survives it. Without this an inherited small-caps leaks through.
        add('font-variant-caps', value.trim().toLowerCase() === 'inherit' ? 'inherit' : capsFromFontVariant(value));
        // Last token(s) = font-family (crude)
        const familyStart = value.lastIndexOf(' ') + 1;
        if (familyStart) add('font-family', value.slice(familyStart).replace(/,.*$/, '').trim());
        break;
      }

      case 'font-variant': {
        // Collapse to the one longhand the export reads, so a nearer `font-variant`
        // or `font-variant-caps` declaration overrides an inherited one by cascade
        // order instead of both riding along as separate keys.
        add('font-variant-caps', value.trim().toLowerCase() === 'inherit' ? 'inherit' : capsFromFontVariant(value));
        break;
      }

      case 'background': {
        // Try to extract background-color
        const colorMatch = value.match(/(?:^|\s)(#[0-9a-f]{3,6}|rgba?\([^)]+\)|[a-z]+)(?:\s|$)/i);
        if (colorMatch && !['url','linear','radial','conic','none','transparent'].some(k => colorMatch[1].startsWith(k))) {
          add('background-color', colorMatch[1]);
        }
        add('background', value); // keep original too
        break;
      }

      case 'border': {
        ['top','right','bottom','left'].forEach(side => add(`border-${side}`, value));
        add('border', value);
        break;
      }
      case 'border-top':    case 'border-right':
      case 'border-bottom': case 'border-left':
        add(prop, value);
        break;

      case 'margin': {
        const [t, r, b, l] = expandBoxShorthand(value);
        add('margin-top',    t); add('margin-right',  r);
        add('margin-bottom', b); add('margin-left',   l);
        break;
      }
      case 'padding': {
        const [t, r, b, l] = expandBoxShorthand(value);
        add('padding-top',    t); add('padding-right',  r);
        add('padding-bottom', b); add('padding-left',   l);
        break;
      }

      case 'list-style': {
        // `list-style: disc outside` / `list-style: none`. The longhand matters to
        // the Word export: it is how it tells a list Word can number itself from
        // one whose marker the stylesheet draws through counters + ::before.
        add('list-style', value);
        value.split(/\s+/).forEach(p => {
          const v = p.trim().toLowerCase();
          if (!v)                                     return;
          if (v === 'inside' || v === 'outside')      add('list-style-position', v);
          else if (/^url\(/i.test(v))                 add('list-style-image', p);
          else                                        add('list-style-type', v);
        });
        break;
      }

      case 'text-decoration': {
        // e.g. "underline dashed red"
        add('text-decoration', value);
        const parts = value.split(/\s+/);
        const lines = ['underline','overline','line-through','none'];
        const styles = ['solid','dashed','dotted','double','wavy'];
        parts.forEach(p => {
          if (lines.includes(p))  add('text-decoration-line',  p);
          if (styles.includes(p)) add('text-decoration-style', p);
          // crude colour detection
          if (/^(#|rgb)/.test(p) || (!lines.includes(p) && !styles.includes(p) && p !== 'none')) {
            add('text-decoration-color', p);
          }
        });
        break;
      }

      default:
        add(prop, value);
    }
  });

  return out;
}

function expandBoxShorthand(value) {
  const parts = value.trim().split(/\s+/);
  const [t = '0', r = t, b = t, l = r] = parts;
  return [t, r, b, l];
}

// ─── Main engine class ────────────────────────────────────────────────────────

class CSSEngine {
  constructor() {
    this._rules = [];  // { selectors, declarations (expanded), spec, order }
  }

  /** Add a stylesheet. Call once per <style> block or external .css file. */
  addSheet(cssText) {
    const parsed = parseCSS(cssText);
    parsed.forEach(rule => {
      const expanded = expandShorthands(rule.declarations);
      rule.selectors.forEach(sel => {
        this._rules.push({
          selector:     sel,
          declarations: expanded,
          spec:         specificity(sel),
          // Monotonic across every sheet, not parseCSS's per-sheet counter:
          // that restarts at 0, so a later sheet's rule could sort before an
          // earlier sheet's and lose the tie it is supposed to win.
          order:        this._rules.length,
        });
      });
    });
  }

  /**
   * Return a plain object of computed CSS properties for the given element.
   * Applies: browser UA defaults → inherited parent styles → matched rules
   * (ordered by specificity + source order) → element inline styles.
   */
  getComputedStyle(el) {
    // 1. UA defaults
    const computed = { ...UA_DEFAULTS[el.tagName?.toLowerCase()] };

    // 2. Inherited properties from parent chain. Importance does not inherit —
    //    an ancestor's `!important` wins there and passes on a plain value here.
    const inherited = this._getInherited(el);
    Object.assign(computed, inherited);

    // Properties currently held by an `!important` declaration; a later normal
    // declaration must not overwrite them (see applyDecls).
    const important = new Set();

    // 3. Stylesheet rules, sorted by specificity then order
    const matched = this._rules
      .filter(r => {
        try { return matchesSelector(el, r.selector); } catch { return false; }
      })
      .sort((a, b) => {
        const sc = compareSpec(a.spec, b.spec);
        return sc !== 0 ? sc : a.order - b.order;
      });

    matched.forEach(rule => {
      const resolved = rule.declarations.map(d => {
        if (d.value !== 'inherit') return d;
        const parentVal = this._getInherited(el)[d.prop];
        return parentVal === undefined ? null : { ...d, value: parentVal };
      }).filter(Boolean);
      applyDecls(computed, resolved, important);
    });

    // 4. Inline styles — beat normal author rules, lose to author `!important`
    //    (an inline `!important` still wins; applyDecls handles the ordering).
    applyDecls(computed, parseInlineDecls(el), important);

    return computed;
  }

  /**
   * Return the declared style of a `:before`/`:after` pseudo-element for `el` by
   * matching the prefix selector (before the pseudo) and merging the winning rules.
   */
  getPseudoStyle(el, pseudo) {
    if (!el || el.nodeType !== 1) return {};
    // Match the pseudo written with one or two colons (:before / ::before) as the
    // TAIL of the selector, so the base is everything before it. Anchoring at the
    // end avoids matching the wrong colon in `p::before` (a plain indexOf(':before')
    // would land on the second colon and leave an invalid base like `p:`).
    const pseudoRe = new RegExp(`::?${pseudo}\\s*$`, 'i');
    const out = {};
    const important = new Set();
    this._rules
      .filter(r => {
        const sel = r.selector;
        const idx = sel.search(pseudoRe);
        if (idx === -1) return false;
        const base = sel.slice(0, idx).trim();
        if (!base) return false;
        try { return matchesSelector(el, base); } catch { return false; }
      })
      .sort((a, b) => compareSpec(a.spec, b.spec) || a.order - b.order)
      .forEach(rule => applyDecls(out, rule.declarations, important));
    return out;
  }

  /** Walk up the DOM and collect the most recent value of each inherited prop */
  _getInherited(el) {
    const result = {};
    let parent = el.parentElement;
    const chain = [];
    while (parent) { chain.unshift(parent); parent = parent.parentElement; }

    chain.forEach(ancestor => {
      const style = this._ownStyle(ancestor);
      Object.keys(style).forEach(prop => {
        if (INHERITED_PROPS.has(prop)) result[prop] = style[prop];
      });
    });
    return result;
  }

  /** Rules + inline for a single element (no inheritance) */
  _ownStyle(el) {
    const own = {};
    const important = new Set();
    const matched = this._rules
      .filter(r => { try { return matchesSelector(el, r.selector); } catch { return false; } })
      .sort((a, b) => compareSpec(a.spec, b.spec) || a.order - b.order);

    matched.forEach(rule => applyDecls(own, rule.declarations, important));
    applyDecls(own, parseInlineDecls(el), important);
    return own;
  }
}

// ─── Helpers ──────────────────────────────────────────────────────────────────

function parseInlineDecls(el) {
  const raw = el?.getAttribute?.('style') || '';
  return expandShorthands(parseDeclarations(raw));
}

/**
 * Write declarations into `target` in cascade order, honouring `!important`:
 * once a property is claimed by an important declaration, only another
 * important declaration may overwrite it. Without this a low-specificity
 * `font-weight: bold !important` loses to a plain rule here while winning in
 * the browser — the exported .docx then disagrees with the editor.
 */
function applyDecls(target, decls, important) {
  decls.forEach(({ prop, value, important: isImportant }) => {
    if (important.has(prop) && !isImportant) return;
    target[prop] = value;
    if (isImportant) important.add(prop);
  });
}

/** Minimal UA stylesheet defaults for common elements */
const UA_DEFAULTS = {
  h1: { 'font-size': '2em',    'font-weight': 'bold',   'margin-top': '0.67em', 'margin-bottom': '0.67em' },
  h2: { 'font-size': '1.5em',  'font-weight': 'bold',   'margin-top': '0.83em', 'margin-bottom': '0.83em' },
  h3: { 'font-size': '1.17em', 'font-weight': 'bold',   'margin-top': '1em',    'margin-bottom': '1em'    },
  h4: { 'font-size': '1em',    'font-weight': 'bold',   'margin-top': '1.33em', 'margin-bottom': '1.33em' },
  h5: { 'font-size': '0.83em', 'font-weight': 'bold',   'margin-top': '1.67em', 'margin-bottom': '1.67em' },
  h6: { 'font-size': '0.67em', 'font-weight': 'bold',   'margin-top': '2.33em', 'margin-bottom': '2.33em' },
  p:  { 'margin-top': '1em',   'margin-bottom': '1em'  },
  b:  { 'font-weight': 'bold'  },
  strong: { 'font-weight': 'bold' },
  em: { 'font-style': 'italic' },
  i:  { 'font-style': 'italic' },
  u:  { 'text-decoration': 'underline' },
  s:  { 'text-decoration': 'line-through' },
  del:{ 'text-decoration': 'line-through' },
  code: { 'font-family': 'monospace' },
  pre:  { 'font-family': 'monospace', 'white-space': 'pre' },
  ul: { 'list-style-type': 'disc',    'margin-left': '40px', 'padding-left': '40px' },
  ol: { 'list-style-type': 'decimal', 'margin-left': '40px', 'padding-left': '40px' },
  li: { 'display': 'list-item' },
  th: { 'font-weight': 'bold', 'text-align': 'center' },
  sup:{ 'vertical-align': 'super', 'font-size': '0.75em' },
  sub:{ 'vertical-align': 'sub',   'font-size': '0.75em' },
  mark: { 'background-color': 'yellow' },
};

// ─── CSS counter simulation (list numbering) ──────────────────────────────────
//
// The template's list markers ("1.", "1.2", "a)") come from CSS counters on
// ol/li `:before` rules, which can't be read as computed style. So we simulate
// the counters in document order (per CSS Lists §counters: reset creates a new
// scoped counter, increment/set act on the innermost in scope, counters(name,".")
// joins every scope outer→inner) and reconstruct each <li>'s marker string.
// Only the two counters this template uses matter: `item` and `subitem`.

/**
 * Convert a lower-alpha ordinal (1→a, 2→b, … 27→aa) for `counter(subitem, lower-alpha)`.
 */
function toLowerAlpha(n) {
  if (n <= 0) return String(n);
  let s = '';
  while (n > 0) {
    n--;
    s = String.fromCharCode(97 + (n % 26)) + s;
    n = Math.floor(n / 26);
  }
  return s;
}

/** Parse a `counter-reset` / `counter-set` / `counter-increment` value string.
 *  e.g. "item"  → [{name:'item', value:default}]
 *       "item 3"→ [{name:'item', value:3}]
 *       "none"  → []
 *  Returns array of {name, value} where value is the explicit number or null. */
function parseCounterOps(value, defaultValue) {
  if (!value || value === 'none' || value === 'inherit') return [];
  const tokens = value.trim().split(/\s+/);
  const ops = [];
  for (let i = 0; i < tokens.length; i++) {
    const name = tokens[i];
    if (/^-?\d+$/.test(name)) continue; // stray number without a name — skip
    let val = defaultValue;
    if (i + 1 < tokens.length && /^-?\d+$/.test(tokens[i + 1])) {
      val = parseInt(tokens[i + 1], 10);
      i++;
    }
    ops.push({ name, value: val });
  }
  return ops;
}

/**
 * Simulate CSS counters over a DOM subtree, returning a Map from each <li> to its
 * marker string ("1.", "1.2", "a)", …). <ul> items are excluded — the caller
 * renders those with a real bullet glyph.
 */
function computeListNumbering(root, engine) {
  const markers = new Map();

  // A scope is an element that introduced counters via counter-reset, holding
  // { counterName -> value }; `scopes` is the outermost→innermost stack in effect.
  const walk = (el, scopes) => {
    if (!el || el.nodeType !== 1) return;

    const style = engine.getComputedStyle(el);

    // 1. counter-reset — establish new counters on a fresh scope for this element.
    //    We push a scope for THIS element (and its descendants) if it resets.
    const resets = parseCounterOps(style['counter-reset'], 0);
    let myScope = null;
    if (resets.length) {
      myScope = { el, counters: {} };
      resets.forEach(({ name, value }) => { myScope.counters[name] = value; });
      scopes = [...scopes, myScope];
    }

    // Helper: find innermost scope that already has `name`.
    const findScope = (name) => {
      for (let i = scopes.length - 1; i >= 0; i--) {
        if (name in scopes[i].counters) return scopes[i];
      }
      return null;
    };
    // Helper: nearest scope to mutate a stray set/increment (create if absent).
    const ensureScope = (name) => {
      const found = findScope(name);
      if (found) return found;
      const target = scopes[scopes.length - 1];
      if (target) { target.counters[name] = 0; return target; }
      return null;
    };

    // 2. counter-set — override the counter value in its innermost scope.
    parseCounterOps(style['counter-set'], 0).forEach(({ name, value }) => {
      const sc = ensureScope(name);
      if (sc) sc.counters[name] = value;
    });

    // 3. counter-increment — bump the innermost scope's counter.
    parseCounterOps(style['counter-increment'], 1).forEach(({ name, value }) => {
      const sc = ensureScope(name);
      if (sc) sc.counters[name] = (sc.counters[name] ?? 0) + value;
    });

    // 4. If this is a numbered <li>, compute its marker from the counters
    //    currently in scope. Only <li> inside an <ol> is numbered; the CSS gives
    //    <ul> items `counter-increment: none`, so they never touch `item`.
    if (el.tagName.toLowerCase() === 'li') {
      const parentTag = el.parentElement?.tagName.toLowerCase();
      if (parentTag === 'ol') {
        const beforeContent = engine.getPseudoStyle?.(el, 'before')?.content;
        if (beforeContent && /\bcounters?\s*\(/.test(beforeContent)) {
          const snapshot = scopes.map(s => ({ ...s.counters }));
          const rendered = renderContentValue(beforeContent, el, snapshot);
          if (rendered) {
            markers.set(el, rendered);
            for (const child of el.children) walk(child, scopes);
            return;
          }
        }

        // Depth = number of enclosing <ol> ancestors (for the top-level "." rule).
        const olDepth = countOlAncestors(el);
        // subitem lettering kicks in wherever counter-increment resolved to it
        // (4th ol level in this template). Detect via computed style, not depth.
        const incAll = parseCounterOps(style['counter-increment'], 1);
        const usesSubitem = incAll.some(op => op.name === 'subitem');

        if (usesSubitem) {
          const sub = findScope('subitem')?.counters['subitem'] ?? 0;
          markers.set(el, `${toLowerAlpha(sub)})`);
        } else {
          // counters(item, ".") — join every `item` value in scope, outer→inner.
          const parts = scopes
            .filter(s => 'item' in s.counters)
            .map(s => s.counters['item']);
          // No `item` counter in scope: this <ol> numbers itself the plain HTML
          // way (list-style-type), so leave it unmarked and let the caller read
          // the marker off the list. Joining nothing here produced a bare ".".
          if (parts.length) {
            const joined = parts.join('.');
            // Top-level list gets a trailing "." (matches `content ... "."`).
            markers.set(el, olDepth <= 1 ? `${joined}.` : joined);
          }
        }
      }
    }

    // 5. Recurse into children in document order.
    for (const child of el.children) walk(child, scopes);
  };

  walk(root, []);
  return markers;
}

// ─── CSS counter simulation (generated content) ───────────────────────────────
//
// computeListNumbering above answers one narrow question — what marker does this
// <li> print — for the counters report templates put on ol/li. The engagement
// letter numbers *everything* (sections, clauses, phases, terms, table rows)
// from named counters printed through `.el-no::before`, so the exporter needs
// the whole counter state at every element, not just at list items.

/** Roman numerals for `counter(name, upper-roman)`; out-of-range falls back to digits. */
function toRoman(n) {
  if (!Number.isFinite(n) || n <= 0 || n >= 4000) return String(n);
  const table = [[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],
                 [50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']];
  let out = '', v = n;
  for (const [val, sym] of table) while (v >= val) { out += sym; v -= val; }
  return out;
}

/**
 * Render a counter value in a CSS counter/list style ("decimal", "upper-roman",
 * "lower-alpha", …). Unknown styles fall back to decimal, as browsers do.
 */
function formatCounterValue(n, style = 'decimal') {
  switch (String(style || 'decimal').trim().toLowerCase()) {
    case 'none':                 return '';
    case 'decimal-leading-zero': return n >= 0 && n < 10 ? `0${n}` : String(n);
    case 'lower-alpha':
    case 'lower-latin':          return toLowerAlpha(n);
    case 'upper-alpha':
    case 'upper-latin':          return toLowerAlpha(n).toUpperCase();
    case 'lower-roman':          return toRoman(n).toLowerCase();
    case 'upper-roman':          return toRoman(n);
    default:                     return String(n);
  }
}

/**
 * Simulate CSS counters over a DOM subtree: Map from each element to the counter
 * scopes in effect at it (outermost first, each a { name: value } snapshot after
 * that element's own reset/set/increment) — what its ::before/::after sees.
 *
 * Per CSS Lists a counter-reset scope covers the element, its descendants AND its
 * following siblings, so scopes are popped when the PARENT's content ends.
 */
function computeCounterState(root, engine) {
  const state = new Map();
  // Implicit document-level scope, never popped: incrementing an out-of-scope
  // counter instantiates it here, keeping document-wide runs continuous.
  const rootScope = { depth: -1, counters: {} };
  const stack = [rootScope];   // { depth, counters: { name: value } }, outermost first

  const findScope = (name) => {
    for (let i = stack.length - 1; i >= 0; i--) if (name in stack[i].counters) return stack[i];
    return null;
  };
  const ensureScope = (name) => {
    const found = findScope(name);
    if (found) return found;
    rootScope.counters[name] = 0;
    return rootScope;
  };

  const walk = (el, depth) => {
    if (!el || el.nodeType !== 1) return;
    const style = engine.getComputedStyle(el);

    const resets = parseCounterOps(style['counter-reset'], 0);
    if (resets.length) {
      const scope = { depth, counters: {} };
      resets.forEach(({ name, value }) => { scope.counters[name] = value; });
      stack.push(scope);
    }
    parseCounterOps(style['counter-set'], 0).forEach(({ name, value }) => {
      const sc = ensureScope(name);
      if (sc) sc.counters[name] = value;
    });
    parseCounterOps(style['counter-increment'], 1).forEach(({ name, value }) => {
      const sc = ensureScope(name);
      if (sc) sc.counters[name] = (sc.counters[name] ?? 0) + value;
    });

    // Copy: later siblings keep mutating these scopes in place.
    state.set(el, stack.map(s => ({ ...s.counters })));

    for (const child of el.children) walk(child, depth + 1);

    // Scopes opened by this element's children expire with this element's content.
    while (stack.length && stack[stack.length - 1].depth > depth) stack.pop();
  };

  walk(root, 0);
  return state;
}

/** Decode CSS string-literal escapes: `\A` → newline, `\2013` → –, `\"` → ". */
function decodeCssString(raw) {
  return raw
    .replace(/\\A\b/gi, '\n')                              // \A → newline
    .replace(/\\([0-9a-f]{1,6})\s?/gi, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/\\(.)/g, '$1');                              // any other escaped char → literal
}

// One token of a `content` value: a quoted string, counter(…)/counters(…),
// attr(…), or a bare keyword (open-quote, none, …) that has no text form.
const CONTENT_TOKEN_RE = /"((?:[^"\\]|\\.)*)"|'((?:[^'\\]|\\.)*)'|(counters?)\(([^()]*)\)|attr\(\s*([\w-]+)\s*\)|([^\s"']+)/g;

/**
 * Render a CSS `content` value to plain text: quoted literals, plus counter()
 * and counters() resolved against `scopes` — the element's entry in the map
 * computeCounterState returns — and attr() read off the element. Tokens with no
 * text form (url(), open-quote, …) are skipped. Returns null when nothing
 * renders, so a caller can tell "no generated content" from "the empty string".
 *
 * @param {object}  [opts]
 * @param {boolean} [opts.counters=true]  Resolve counter()/counters(). Callers
 *   that already number the element another way (a list writer emitting <li>
 *   markers) turn this off, so the number is not printed a second time.
 */
function renderContentValue(content, el, scopes = [], { counters = true } = {}) {
  if (!content) return null;
  const v = content.trim();
  if (!v || v === 'none' || v === 'normal') return null;

  // counter(name): innermost scope holding it. counters(name, sep): every scope
  // holding it, joined outer→inner.
  const values = (name, all) => {
    const found = [];
    for (const scope of scopes) if (name in scope) found.push(scope[name]);
    if (!found.length) return [0];
    return all ? found : [found[found.length - 1]];
  };

  let out = '', rendered = false;
  CONTENT_TOKEN_RE.lastIndex = 0;
  for (let m; (m = CONTENT_TOKEN_RE.exec(v)) !== null; ) {
    const [, dq, sq, counterFn, args, attrName] = m;

    if (dq !== undefined || sq !== undefined) {
      out += decodeCssString(dq !== undefined ? dq : sq);
      rendered = true;
      continue;
    }

    if (counterFn) {
      if (!counters) return null;   // the whole value belongs to the other writer
      const all = counterFn.toLowerCase() === 'counters';
      // counter(name, style) | counters(name, separator, style)
      const parts = args.split(',').map(a => a.trim()).filter(Boolean);
      const name = parts[0];
      if (!name) continue;
      const sepRaw = all ? parts[1] : undefined;
      const sep = sepRaw ? decodeCssString(sepRaw.replace(/^(['"])([\s\S]*)\1$/, '$2')) : '';
      const style = (all ? parts[2] : parts[1]) || 'decimal';
      out += values(name, all).map(n => formatCounterValue(n, style)).join(sep);
      rendered = true;
      continue;
    }

    if (attrName) {
      out += el?.getAttribute?.(attrName) ?? '';
      rendered = true;
      continue;
    }
    // Bare keyword (open-quote, no-close-quote, …): no text form.
  }

  return rendered && out.length ? out : null;
}

/** Count <ol> ancestors of an element (including its direct parent if <ol>). */
function countOlAncestors(el) {
  let n = 0, p = el.parentElement;
  while (p) {
    if (p.tagName.toLowerCase() === 'ol') n++;
    p = p.parentElement;
  }
  return n;
}
export { parseCSS, matchesSelector, computeListNumbering, formatCounterValue, computeCounterState, renderContentValue, CSSEngine };
