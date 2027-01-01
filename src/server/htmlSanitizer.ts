import { JSDOM } from 'jsdom';

import { sanitizeCssUrls } from './cssSanitizer';

const FORBIDDEN_TAGS = ['script', 'iframe', 'object', 'embed', 'applet', 'base', 'link', 'frame', 'frameset'];

const FETCHED_ATTRS = new Set(['src', 'srcset', 'poster', 'background', 'data']);

// href fetches a subresource everywhere except a hyperlink, which Chromium
// never follows while rendering — so <a href="https://…"> stays clickable.
const LINK_TAGS = new Set(['a', 'area']);

const isDataUri = (value: string): boolean => /^data:/i.test(value.trim());

const isInert = (value: string): boolean => isDataUri(value) || value.trim().startsWith('#');

const fetchesSubresource = (attr: string, tag: string): boolean =>
  FETCHED_ATTRS.has(attr) || ((attr === 'href' || attr === 'xlink:href') && !LINK_TAGS.has(tag));

export interface SanitizedHtml {
  html: string;
  removed: number;
}

export function sanitizeEditorHtml(html: string): SanitizedHtml {
  const dom = new JSDOM(html);
  const { document } = dom.window;
  let removed = 0;

  for (const tag of FORBIDDEN_TAGS) {
    for (const el of Array.from(document.querySelectorAll(tag))) {
      el.remove();
      removed++;
    }
  }

  for (const meta of Array.from(document.querySelectorAll('meta[http-equiv]'))) {
    meta.remove();
    removed++;
  }

  for (const el of Array.from(document.querySelectorAll('*'))) {
    const tag = el.tagName.toLowerCase();

    for (const attr of Array.from(el.attributes)) {
      const name = attr.name.toLowerCase();

      if (name.startsWith('on') || (fetchesSubresource(name, tag) && !isInert(attr.value))) {
        el.removeAttribute(attr.name);
        removed++;
      }
    }
  }

  for (const style of Array.from(document.querySelectorAll('style'))) {
    const cleaned = sanitizeCssUrls(style.textContent ?? '');
    if (cleaned.removed) {
      style.textContent = cleaned.css;
      removed += cleaned.removed;
    }
  }

  for (const el of Array.from(document.querySelectorAll('[style]'))) {
    const cleaned = sanitizeCssUrls(el.getAttribute('style') ?? '');
    if (cleaned.removed) {
      el.setAttribute('style', cleaned.css);
      removed += cleaned.removed;
    }
  }

  return { html: dom.serialize(), removed };
}
