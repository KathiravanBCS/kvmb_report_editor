// @vitest-environment jsdom
import { expect, it } from 'vitest';

import { fillVariables } from '../src/core/document';

const tag = (id: number, name: string) => `<span class="variable-tag" contenteditable="false" data-variable="${id}">{{${name}}}</span>`;

it('fills tags by name and id, as text, everywhere in the document', () => {
    const filled = fillVariables(
        {
            html: `<p>${tag(1, 'client')} ${tag(2, 'city')} ${tag(3, 'left')}</p>`,
            headerFooter: { header: `<div>${tag(1, 'client')}</div>`, footer: '' },
        },
        { client: '<b>Acme</b>', 2: 'Line 1\nLine 2' }
    );

    expect(filled.html).toContain('&lt;b&gt;Acme&lt;/b&gt;');
    expect(filled.html).toContain('Line 1<br>Line 2');
    expect(filled.html).toContain('{{left}}');
    expect(filled.headerFooter!.header).toContain('Acme');
    expect(filled.headerFooter!.header).not.toContain('{{client}}');
});

it('does not take inherited object properties for values', () => {
    const html = `<p>${tag(1, 'constructor')}</p>`;
    expect(fillVariables({ html }, {}).html).toContain('{{constructor}}');
});
