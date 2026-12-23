import { describe, expect, it } from 'vitest';

import { cssPictureUrl } from './css-url';
import { quotedCssUrl } from './quoted-css-url';

const PNG = 'data:image/png;base64,AAAA';

describe('quotedCssUrl', () => {
	it('keeps an ordinary address as it is, in quotes', () => {
		expect(quotedCssUrl(PNG)).toBe(`url("${PNG}")`);
		expect(quotedCssUrl("https://example.test/a (1)'s.png?x=1#y")).toBe(
			`url("https://example.test/a (1)'s.png?x=1#y")`,
		);
	});

	it('leaves nothing in the address that ends the string', () => {
		const css = quotedCssUrl('a"b\\c\nd\re\ff');
		expect(css).toBe('url("a%22b%5Ccdef")');
		expect(css.slice(5, -2)).not.toMatch(/["\\\n\r\f]/u);
	});
});

describe('cssPictureUrl', () => {
	it('builds the url of an embedded, an object and a linked picture', () => {
		expect(cssPictureUrl(PNG)).toBe(`url("${PNG}")`);
		expect(cssPictureUrl('blob:https://example.test/1-2')).toBe(
			'url("blob:https://example.test/1-2")',
		);
		expect(cssPictureUrl('https://example.test/a.png')).toBe('url("https://example.test/a.png")');
		expect(cssPictureUrl("data:image/svg+xml;utf8,<svg viewBox='0 0 1 1'/>")).toBe(
			`url("data:image/svg+xml;utf8,<svg viewBox='0 0 1 1'/>")`,
		);
	});

	it('keeps a picture address one address, whatever follows its type', () => {
		const css = cssPictureUrl('data:image/png;base64,AAAA"), url("https://example.test/b.png');
		expect(css?.match(/"/gu)).toHaveLength(2);
		expect(css).toMatch(/^url\("[^"]*"\)$/u);
	});

	it('refuses what is no picture address', () => {
		for (const value of [
			undefined,
			null,
			'',
			7,
			{},
			'ppt/media/image1.png',
			'data:text/html,<p>',
			'data:x',
			'javascript:void 0',
			'file:///C:/a.png',
			'//example.test/a.png',
			'blob:a" b',
			'none',
		]) {
			expect(cssPictureUrl(value), String(value)).toBeUndefined();
		}
	});
});
