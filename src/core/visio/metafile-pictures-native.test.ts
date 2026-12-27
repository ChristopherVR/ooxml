import { readFileSync } from 'node:fs';
import { convertMetafileToSvgTree } from 'emf-converter';
import { expect, it } from 'vitest';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { convertMetafileToImage } from './metafile-image';
import { inspectMetafileImage } from './metafile-markup';
import { parseVsdx } from './parser';
import native from './__fixtures__/metafile-pictures-native.json';

const metafileConverter = convertMetafileToSvgTree as VisioMetafileTreeConverter;
const drawing = async () => {
	const url = new URL('./__fixtures__/metafile-pictures-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)), { metafileConverter });
	return (name: string) => {
		const image = pages[0]!.shapes.find((shape) => shape.nameU === name)!.image!;
		return { image, markup: new TextDecoder().decode(image.bytes) };
	};
};

it('places the frame of a metafile as Visio does', async () => {
	const picture = await drawing();
	for (const [name, { frame, drawn }] of Object.entries(native)) {
		const { image, markup } = picture(name);
		expect(image, name).toMatchObject({
			mimeType: 'image/svg+xml',
			sourceMimeType: 'image/x-emf',
		});
		const [left, top, width, height] = /viewBox="([^"]+)"/.exec(markup)![1]!.split(' ').map(Number);
		// Small metafiles are replayed larger, so that pixels in them do not show.
		const scale = Math.round(width! / frame[0]!);
		expect(scale, name).toBe(name === 'EMF' ? 2 : 1);
		expect(width! / scale, name).toBeCloseTo(frame[0]!, 0);
		expect(height! / scale, name).toBeCloseTo(frame[1]!, 0);
		// The first thing drawn, measured from the corner of the frame.
		const first = new RegExp(`<path d="M([-\\d.]+)[ ]?([-\\d.]+)[^>]*fill="${drawn.fill}"`).exec(
			markup,
		)!;
		expect((Number(first[1]) - left!) / scale, name).toBeCloseTo(drawn.x, 0);
		expect((Number(first[2]) - top!) / scale, name).toBeCloseTo(drawn.y, 0);
		expect(markup, name).toContain(`>${name}<`);
	}
});

it('draws a Windows metafile stored as .emf', async () => {
	const { markup } = (await drawing())('WMF');
	expect(markup).toContain('#ad448e');
	expect(markup).toContain('#f0c027');
});

it('keeps nothing active from a converter', async () => {
	const emf = new Uint8Array(88);
	const view = new DataView(emf.buffer);
	view.setUint32(0, 1, true);
	view.setUint32(40, 0x464d4520, true);
	const convert = (child: unknown) =>
		convertMetafileToImage(emf, () =>
			Promise.resolve({ tag: 'svg', attrs: { width: 4, height: 2 }, children: [child] }),
		);
	const image = await convert({ tag: 'text', attrs: { fill: 'url(#a)' }, text: '<b>&"' });
	if (!('image' in image)) throw new Error(image.failure);
	expect(inspectMetafileImage(image.image.bytes)).toEqual({
		pixelWidth: 4,
		pixelHeight: 2,
		pixels: 0,
	});
	for (const child of [
		{ tag: 'script', attrs: {} },
		{ tag: 'foreignObject', attrs: {} },
		{ tag: 'path', attrs: { onload: 'x()' } },
		{ tag: 'path', attrs: { fill: 'url(https://example.com/a)' } },
		{ tag: 'path', attrs: { 'a b': '1' } },
		{ tag: 'image', attrs: { href: 'https://example.com/a.png' } },
	])
		expect(await convert(child), JSON.stringify(child)).toEqual({ failure: 'content' });
	const text = (markup: string) => inspectMetafileImage(new TextEncoder().encode(markup));
	expect(text('<svg width="4" height="2"><script></script></svg>')).toBeUndefined();
	expect(text('<svg width="4" height="2"><g></svg>')).toBeUndefined();
	expect(text('<svg width="4" height="2"></svg><svg></svg>')).toBeUndefined();
	expect(text('<!DOCTYPE svg><svg width="4" height="2"></svg>')).toBeUndefined();
	for (const odd of [
		'<script \n></script \n>',
		"<g id='a'></g>",
		'<g\t></g>',
		'<g></g >',
		'<!-- -->',
		'a > b',
	])
		expect(text(`<svg width="4" height="2">${odd}</svg>`), odd).toBeUndefined();
	expect(text('<svg width="4" height="2"><text>a &gt; b</text></svg>')).toBeDefined();
});
