import { describe, expect, it } from 'vitest';

import { tokenizeHtml } from './html-tokens';

describe('tokenizeHtml past its token limit', () => {
	it('returns the rest as one text token with complete tags removed', () => {
		const tokens = tokenizeHtml('<b>one</b> a < b <i>two</i> <unclosed', 1);
		expect(tokens.at(-1)).toEqual({ kind: 'text', text: 'one a < b two <unclosed' });
	});

	it('stays linear on many unclosed angle brackets', () => {
		const started = performance.now();
		tokenizeHtml('<b>x</b>' + '<'.repeat(200_000), 1);
		expect(performance.now() - started).toBeLessThan(2000);
	});
});

describe('tokenizeHtml and tags too long to read', () => {
	const long = 'R0lGODlh'.repeat(5_000);

	it('has the element without its attributes, and never the markup as text', () => {
		const html = `<p>a<img alt="x" src="data:image/gif;base64,${long}">b<br data-x='${long}>'/>c</p>`;
		expect(tokenizeHtml(html)).toEqual([
			{ kind: 'open', name: 'p', attrs: new Map(), selfClosing: false },
			{ kind: 'text', text: 'a' },
			{ kind: 'open', name: 'img', attrs: new Map(), selfClosing: false },
			{ kind: 'text', text: 'b' },
			{ kind: 'open', name: 'br', attrs: new Map(), selfClosing: true },
			{ kind: 'text', text: 'c' },
			{ kind: 'close', name: 'p' },
		]);
		expect(tokenizeHtml(`<script src="${long}">x()</script>y`)).toEqual([
			{ kind: 'text', text: '' },
			{ kind: 'text', text: 'y' },
		]);
	});

	it('keeps text with a "<" in it that no tag follows', () => {
		for (const text of [`a <b then it's ${long}`, `a <b "${long}" <`, `a <b ${long} <i`])
			expect(tokenizeHtml(text)).toEqual([{ kind: 'text', text }]);
	});

	it('stays linear on many tags that never close', () => {
		const started = performance.now();
		for (const tag of ['<a "', `<a '"`, `<a "'`, `<a "${'x'.repeat(9_000)}`])
			tokenizeHtml(tag.repeat(Math.ceil(400_000 / tag.length)));
		expect(performance.now() - started).toBeLessThan(5000);
	});

	it('hands over the markup of a formula as a whole, when asked', () => {
		const html = 'a <math><mi>x</mi></math> b';
		const [before, formula, after] = tokenizeHtml(html, undefined, { math: true });
		expect([before, after]).toEqual([
			{ kind: 'text', text: 'a ' },
			{ kind: 'text', text: ' b' },
		]);
		expect(formula).toMatchObject({ kind: 'open', name: 'math' });
		expect(JSON.stringify(formula)).toContain('<math><mi>x</mi></math>');
		// Otherwise it is left out with its letters.
		expect(tokenizeHtml(html).some((token) => token.kind === 'open')).toBe(false);
	});

	it('keeps one whose elements have a prefix, up to its own end', () => {
		const html = 'a <mml:math xmlns:mml="m"><mml:mi>x</mml:mi></mml:math> b';
		const tokens = tokenizeHtml(html, undefined, { math: true });
		expect(tokens).toHaveLength(3);
		expect(tokens[1]).toMatchObject({ kind: 'open', name: 'math' });
		expect(JSON.stringify(tokens[1])).toContain('</mml:math>');
		expect(tokens[2]).toEqual({ kind: 'text', text: ' b' });
	});
});
