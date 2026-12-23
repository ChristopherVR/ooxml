import { describe, expect, it } from 'vitest';

import { cssPaint } from '../color/css-paint';
import { cssDeclarationValue } from '../text/css-declaration';
import { cssPictureUrl } from './css-url';
import { cssDrawingUrl, quotedCssUrl } from './quoted-css-url';

const PNG = 'data:image/png;base64,AAAA';

describe('quotedCssUrl', () => {
	it('keeps an ordinary address as it is, in quotes', () => {
		expect(quotedCssUrl(PNG)).toBe(`url("${PNG}")`);
		expect(quotedCssUrl("https://example.test/a b's.png?x=1#y")).toBe(
			`url("https://example.test/a b's.png?x=1#y")`,
		);
	});

	it('writes brackets and the start of a comment as a URL encodes them', () => {
		expect(quotedCssUrl('https://example.test/a(1)/*.png')).toBe(
			'url("https://example.test/a%281%29/%2A.png")',
		);
		expect(quotedCssUrl('a/\n*b')).toBe('url("a/%2Ab")');
	});

	it('is one value to every reader of a style, whatever the address', () => {
		for (const address of [PNG, 'a"b\\c)d(e;f/*g*/h', "a'b", 'a\nb']) {
			const css = quotedCssUrl(address);
			expect(cssDeclarationValue(css), address).toBe(css);
		}
	});

	it('leaves nothing in the address that ends the string', () => {
		const css = quotedCssUrl('a"b\\c\nd\re\ff');
		expect(css).toBe('url("a%22b%5Ccdef")');
		expect(css.slice(5, -2)).not.toMatch(/["\\\n\r\f]/u);
	});
});

describe('cssDrawingUrl', () => {
	it('is the drawing, encoded, and a paint of its own', () => {
		const svg = `<svg a="b"><g transform="rotate(45)" fill="url(#c)"/></svg>`;
		const css = cssDrawingUrl(svg);
		expect(css.startsWith('url("data:image/svg+xml,')).toBe(true);
		expect(css.slice(5, -2)).not.toMatch(/["()\\]/u);
		expect(decodeURIComponent(css.slice(css.indexOf(',') + 1, -2))).toBe(svg);
		expect(cssPaint(css)).toBe(css);
		expect(cssDeclarationValue(css)).toBe(css);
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
