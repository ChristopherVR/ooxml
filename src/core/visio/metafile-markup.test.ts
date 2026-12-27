import { expect, it } from 'vitest';
import { inspectMetafileImage, metafileMarkup } from './metafile-markup';

const inspect = (inside: string, attributes = '') =>
	inspectMetafileImage(
		new TextEncoder().encode(`<svg width="4" height="2"${attributes}>${inside}</svg>`),
	);
const tree = (attrs: Record<string, unknown>, tag = 'path') => ({
	tag: 'svg',
	attrs: { width: 4, height: 2 },
	children: [{ tag, attrs }],
});

it('reads back what it wrote', () => {
	const drawn = metafileMarkup({
		tag: 'svg',
		attrs: { xmlns: 'http://www.w3.org/2000/svg', width: 4, height: 2 },
		children: [
			{ tag: 'text', attrs: { 'xml:space': 'preserve', fill: 'url(#a)' }, text: '<b>&"' },
			{ tag: 'image', attrs: { href: 'data:image/png;base64,AAAA' } },
		],
	});
	if ('failure' in drawn) throw new Error(drawn.failure);
	expect(inspectMetafileImage(new TextEncoder().encode(drawn.markup))).toEqual({
		pixelWidth: 4,
		pixelHeight: 2,
		pixels: 0,
	});
});

it.each([
	['a numeric entity', '<path fill="&#117;rl(https://example.test/a)"></path>'],
	['an unknown entity', '<path fill="&other;"></path>'],
	['an entity in text', '<text>&#60;</text>'],
	['a bare ampersand', '<text>a & b</text>'],
	['a base address', '<g xml:base="https://example.test/"></g>'],
	['another value of xml:space', '<g xml:space="default"></g>'],
	['a handler behind a prefix', '<g a:onload="x()"></g>'],
	['an address behind a prefix', '<image xlink:href="data:image/png;base64,AAAA"></image>'],
	['a namespace of its own', '<g xmlns="http://www.w3.org/1999/xhtml"></g>'],
	['a prefix of its own', '<g xmlns:a="http://www.w3.org/2000/svg"></g>'],
	['an SVG picture', '<image href="data:image/svg+xml;base64,PHN2Zz48L3N2Zz4="></image>'],
	['a CSS source', '<g style="fill:src(https://example.test/a)"></g>'],
])('refuses %s', (_name, inside) => {
	expect(inspect(inside)).toBeUndefined();
});

it('accepts the namespace declarations a picture may have', () => {
	const xlink = ' xmlns:xlink="http://www.w3.org/1999/xlink"';
	expect(inspect('', ` xmlns="http://www.w3.org/2000/svg"${xlink}`)).toBeDefined();
	expect(inspect('', ' xmlns:xlink="https://example.test/"')).toBeUndefined();
});

it('says whether a picture is too large or more than a still picture', () => {
	expect(metafileMarkup(tree({ onload: 'x()' }))).toEqual({ failure: 'content' });
	expect(metafileMarkup(tree({}, 'script'))).toEqual({ failure: 'content' });
	expect(metafileMarkup(tree({ d: 'M'.repeat(9 * 1024 * 1024) }))).toEqual({ failure: 'output' });
});
