import { describe, expect, it } from 'vitest';
import type { DrawingContext } from './drawing';
import { parseDrawing } from './drawing';
import { drawingShapeSvg } from './shape-svg';
import { pictureTile } from './shape-model';
import { pictureHeaderSize } from './vml-tile';
import { parseXml } from './xml';

const context = (sized = true): DrawingContext => ({
	rels: new Map([
		[
			'rId1',
			{
				id: 'rId1',
				type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
				target: 'word/media/a.png',
				mode: 'Internal' as const,
			},
		],
	]),
	contentTypes: { defaults: new Map([['png', 'image/png']]), overrides: new Map() },
	mediaParts: new Set(['word/media/a.png']),
	...(sized && { pictureSizes: new Map([['word/media/a.png', { width: 24, height: 16 }]]) }),
});
const tiled = (fill: string, name = 'rect', attributes = '', sized = true) =>
	parseDrawing(
		parseXml(
			`<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><v:${name} ${attributes} style="position:absolute;width:75pt;height:75pt" fillcolor="red"><v:fill r:id="rId1" type="tile" ${fill}/></v:${name}></w:pict>`,
		).documentElement,
		context(sized),
	);
const pictureOf = (image: ReturnType<typeof tiled>) => image.shape?.groupChildren?.[0]?.picture;

describe('a tiled VML picture fill', () => {
	it('repeats the picture at a pixel for each of its own', () => {
		const image = tiled('');
		expect(pictureOf(image)?.tile).toEqual({ xPx: 0, yPx: 0, widthPx: 24, heightPx: 16 });
		const svg = drawingShapeSvg(image) ?? '';
		expect(svg).toMatch(/<pattern [^>]*width="24"[^>]*height="16"/u);
		expect(svg).toContain('href="docx-part:word/media/a.png"');
		expect(svg).toMatch(/fill="url\(#[^)]+-tile\)"/u);
	});

	it('takes the size and origin that the fill gives', () => {
		expect(pictureOf(tiled('size="12pt,6pt" origin=".5,.5"', 'rect', '', false))?.tile).toEqual({
			xPx: -8,
			yPx: -4,
			widthPx: 16,
			heightPx: 8,
		});
	});

	it('keeps the fill colour where the size of the picture is not known', () => {
		const image = tiled('', 'rect', '', false);
		expect(image.shape?.groupChildren).toBeUndefined();
		expect(image.shape?.fill).toMatchObject({ kind: 'solid' });
	});

	it('is cut to the corners of a rounded rectangle', () => {
		const corner = (attributes: string) =>
			pictureOf(tiled('', 'roundrect', attributes))?.geometry?.adjustments?.adj;
		expect(corner('')).toBe(20_000);
		expect(corner('arcsize="10923f"')).toBe(16_667);
		expect(corner('arcsize="5%"')).toBe(5_000);
		expect(corner('arcsize="0"')).toBe(0);
		expect(corner('arcsize="1"')).toBe(50_000);
	});

	it('refuses a tile no painter could repeat', () => {
		const tile = { xPx: 0, yPx: 0, widthPx: 10, heightPx: 10 };
		expect(pictureTile(tile)).toEqual(tile);
		for (const broken of [{ widthPx: 0.001 }, { heightPx: Number.NaN }, { xPx: 1e300 }])
			expect(pictureTile({ ...tile, ...broken })).toBeUndefined();
	});

	it('reads the size of a PNG and a GIF header', () => {
		const png = new Uint8Array(24);
		png.set([0x89, 0x50, 0x4e, 0x47]);
		png.set([0, 0, 0, 7, 0, 0, 0, 9], 16);
		expect(pictureHeaderSize(png)).toEqual({ width: 7, height: 9 });
		const gif = new Uint8Array(24);
		gif.set([0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 5, 0, 6, 0]);
		expect(pictureHeaderSize(gif)).toEqual({ width: 5, height: 6 });
		expect(pictureHeaderSize(new Uint8Array(10))).toBeUndefined();
	});
});
