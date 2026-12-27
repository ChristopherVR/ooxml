import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { encodeBase64 } from '../../digest';
import { encodePng } from '../../drawingml/raster-encode';
import { SvgExporter } from '../converter';
import { PptxHandler } from '../core';
import type { PptxElement, PptxImageLayout } from '../core/types';
import { exportPptxPdf } from './index';

/** Four pixels by two, the last one of which can be see-through. */
const png = (last = 255) =>
	`data:image/png;base64,${encodeBase64(
		encodePng(
			4,
			2,
			new Uint8Array(24).fill(90),
			Uint8Array.from({ length: 8 }).fill(255).fill(last, 7),
		),
	)}`;
const picture = (tile: PptxImageLayout, more: object = {}): PptxElement =>
	({
		...{ id: 'p', type: 'picture', x: 20, y: 40, width: 200, height: 100, imageData: png() },
		...tile,
		...more,
	}) as PptxElement;
const deck = (...elements: PptxElement[]) => ({
	width: 400,
	height: 300,
	slides: [{ id: '1', rId: 'rId1', slideNumber: 1, elements }],
});
async function drawn(...elements: PptxElement[]) {
	const { bytes, report } = await exportPptxPdf(deck(...elements));
	const text = new TextDecoder('latin1').decode(bytes);
	const patterns = [...text.matchAll(/\/XStep (\S+) \/YStep (\S+) \/Matrix \[([^\]]*)\]/g)];
	return {
		report,
		text,
		patterns: patterns.map(([, x, y, matrix]) => [x, y, ...matrix!.split(' ')].map(Number)),
	};
}

it('repeats a picture at its own size from the point it is aligned to', async () => {
	const { patterns, report } = await drawn(
		picture({ tileScaleX: 2, tileScaleY: 3, tileOffsetX: 5, tileAlignment: 'tr' }),
	);
	// Eight pixels by six; the last tile ends five pixels right of the right edge.
	expect(patterns).toEqual([[8, 6, 0.75, 0, 0, -0.75, (20 + 192 + 5) * 0.75, (300 - 40) * 0.75]]);
	expect(report).toMatchObject({ notes: [], omitted: [] });
});

it('mirrors every other tile and takes a tile without a scale at 100%', async () => {
	const flips = (['x', 'y', 'xy'] as const).map((tileFlip) => picture({ tileFlip }));
	const { patterns, text } = await drawn(...flips);
	expect(patterns.map(([x, y]) => [x, y])).toEqual([
		[8, 2],
		[4, 4],
		[8, 4],
	]);
	// One picture in the file, however often it is drawn.
	expect(text.match(/\/Subtype \/Image/g)).toHaveLength(1);
	const svg = SvgExporter.exportSlide(deck(flips[0]!).slides[0]!, 400, 300, { forBrowser: true });
	expect(svg).toContain('<pattern');
});

it('tiles the picture fill of a shape', async () => {
	const { patterns, report } = await drawn({
		...{ id: 's', type: 'shape', shapeType: 'ellipse', x: 0, y: 0, width: 100, height: 100 },
		shapeStyle: {
			fillMode: 'image',
			fillImageMode: 'tile',
			fillImageUrl: png(),
			fillImageLayout: { tileScaleX: 2 },
		},
	} as PptxElement);
	expect(patterns).toEqual([[8, 2, 0.75, 0, 0, -0.75, 0, 225]]);
	expect(report).toMatchObject({ notes: [], omitted: [] });
});

it('says so when tiles are too small to repeat, and when a see-through one casts no shadow', async () => {
	const tiny = await drawn(picture({ tileScaleX: 0.001, tileScaleY: 0.001 }));
	expect(tiny.patterns).toEqual([]);
	expect(tiny.report.notes).toEqual(['A tiled picture is stretched.']);
	const shapeStyle = {
		shadowColor: '#000000',
		shadowBlur: 8,
		shadowOffsetX: 6,
		shadowOpacity: 0.6,
	};
	const solid = await drawn(picture({ tileScaleX: 1 }, { shapeStyle }));
	expect(solid.report.notes).toEqual([]);
	const open = await drawn(picture({ tileScaleX: 1 }, { shapeStyle, imageData: png(0) }));
	expect(open.report.notes).toEqual(['Blur and soft-edge filters are not applied.']);
});

it('puts the tiles where PowerPoint has them', async () => {
	const file = await readFile(
		new URL(
			'../__tests__/integration/fixtures/native-picture-tile-placement.pptx',
			import.meta.url,
		),
	);
	const handler = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(file).buffer);
		const { bytes, report } = await exportPptxPdf(data, {
			loadImage: (path) => handler.getMediaArrayBuffer(path),
		});
		expect(report).toMatchObject({ notes: [], omitted: [] });
		// `native-picture-tile-placement.md`: the slide picture has its red bands where these start them.
		const text = new TextDecoder('latin1').decode(bytes);
		expect(text).toContain('/XStep 72 /YStep 86.4 /Matrix [0.75 0 0 -0.75 305 383.2]');
		expect(text).toContain('/XStep 120 /YStep 86.4 /Matrix [0.75 0 0 -0.75 629 383.2]');
	} finally {
		handler.dispose();
	}
});

it('repeats thousands of mirrored pictures in reasonable time', async () => {
	const started = performance.now();
	const many = Array.from({ length: 2000 }, () => picture({ tileFlip: 'xy' }));
	expect((await drawn(...many)).patterns).toHaveLength(2000);
	expect(performance.now() - started).toBeLessThan(10_000);
});
