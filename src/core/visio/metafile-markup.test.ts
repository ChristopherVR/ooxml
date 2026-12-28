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
/** The address of a picture inside the picture, as the converter writes a Windows metafile in it. */
const nested = (inside: string, start = '<svg width="4" height="2">') =>
	`data:image/svg+xml;base64,${btoa(`${start}${inside}</svg>`)}`;
const image = (href: string) => `<image href="${href}"/>`;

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
	['an SVG picture without a size', image(nested('', '<svg>'))],
	['a script in an SVG picture', image(nested('<script></script>'))],
	['a handler in an SVG picture', image(nested('<g onload="x()"/>'))],
	['an address in an SVG picture', image(nested(image('https://example.test/a.png')))],
	[
		'a declaration in an SVG picture',
		image(nested('', '<!DOCTYPE svg><svg width="4" height="2">')),
	],
	['two SVG pictures in one address', image(nested('</svg><svg width="4" height="2">'))],
	['an SVG picture that is not base64', '<image href="data:image/svg+xml;base64,A"/>'],
	['an SVG picture as plain text', '<image href="data:image/svg+xml,%3Csvg/%3E"/>'],
	['an SVG picture of another element', `<path href="${nested('')}"/>`],
	['a closing tag that is empty', '<g></g/>'],
	['a CSS source', '<g style="fill:src(https://example.test/a)"></g>'],
])('refuses %s', (_name, inside) => {
	expect(inspect(inside)).toBeUndefined();
});

it('accepts the namespace declarations a picture may have', () => {
	const xlink = ' xmlns:xlink="http://www.w3.org/1999/xlink"';
	expect(inspect('', ` xmlns="http://www.w3.org/2000/svg"${xlink}`)).toBeDefined();
	expect(inspect('', ' xmlns:xlink="https://example.test/"')).toBeUndefined();
});

it('accepts SVG pictures inside each other as deep as the converter draws them', () => {
	const levels = (count: number): string =>
		count ? nested(image(levels(count - 1))) : nested('<path d="M0 0"/>');
	expect(inspect(image(levels(2)))).toEqual({ pixelWidth: 4, pixelHeight: 2, pixels: 0 });
	expect(metafileMarkup(tree({ href: levels(2) }, 'image'))).toHaveProperty('markup');
	expect(inspect(image(levels(3)))).toBeUndefined();
	expect(metafileMarkup(tree({ href: levels(3) }, 'image'))).toEqual({ failure: 'content' });
});

it('counts what SVG pictures hold with the rest of the picture', () => {
	const png = new Uint8Array(30);
	const view = new DataView(png.buffer);
	view.setUint32(0, 0x89504e47);
	view.setUint32(16, 4000);
	view.setUint32(20, 4000);
	const photo = (salt: number) => {
		png[29] = salt;
		return `data:image/png;base64,${btoa(String.fromCharCode(...png))}`;
	};
	const one = tree({ href: nested(image(photo(1)) + image(photo(2))) }, 'image');
	expect(metafileMarkup(one)).toMatchObject({ pixels: 32_000_000 });
	const { children } = tree({ href: photo(3) }, 'image');
	expect(metafileMarkup({ ...one, children: [...one.children, ...children] })).toEqual({
		failure: 'pixels',
	});
	const shapes = image(nested('<g/>'.repeat(110_000)));
	expect(inspect(shapes)).toBeDefined();
	expect(inspect(shapes + shapes)).toBeUndefined();
});

it('says whether a picture is too large or more than a still picture', () => {
	expect(metafileMarkup(tree({ onload: 'x()' }))).toEqual({ failure: 'content' });
	expect(metafileMarkup(tree({}, 'script'))).toEqual({ failure: 'content' });
	expect(metafileMarkup(tree({ d: 'M'.repeat(9 * 1024 * 1024) }))).toEqual({ failure: 'output' });
});
