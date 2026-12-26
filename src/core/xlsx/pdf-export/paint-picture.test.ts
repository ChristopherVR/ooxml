import { inflateSync } from 'node:zlib';
import { expect, it } from 'vitest';
import type { DrawingPictureEffect } from '../../drawingml/picture-effects';
import { encodeJpeg } from '../../drawingml/raster-resample';
import { encodePng } from '../../drawingml/raster-encode';
import type { DrawingColor } from '../../drawingml/types';
import { openPdf } from '../../pdf';
import { pdfPictureResource } from '../../pdf/write';
import { createEditSession } from '../edit/session';
import { pictureAnchorAt } from '../layout/anchors';
import type { ImageObject, Workbook } from '../model';
import { createWorkbook } from '../workbook';
import { exportXlsxPdf } from './index';

const LEFT_OUT = 'Some worksheet picture effects were left out.';
/** Two pixels: a dark red one and a white one. */
const PNG = encodePng(2, 1, Uint8Array.of(100, 0, 0, 255, 255, 255));
const srgb = (value: string, ...alpha: string[]): DrawingColor => ({
	kind: 'srgb',
	value,
	transforms: alpha.map((amount) => ({ name: 'alpha', value: amount })),
});

function pictureBook(look: Partial<ImageObject>, bytes = PNG, mime = 'image/png') {
	const book = createWorkbook();
	const edit = createEditSession(book, { recalc: false });
	edit.addImage(0, bytes, mime, pictureAnchorAt({ row: 1, col: 1 }, 80, 40));
	Object.assign(book.sheets[0]!.drawings[0]!, look);
	return { book, edit };
}

async function print(book: Workbook, options?: Parameters<typeof exportXlsxPdf>[1]) {
	const { bytes, report } = await exportXlsxPdf(book, options);
	const page = await (await openPdf(bytes)).page(0, { images: true });
	const [image] = page.images;
	const samples = image?.data && pdfPictureResource(image.data);
	return { bytes, page, samples, reported: report.notes.some((note) => note.includes(LEFT_OUT)) };
}
const printed = (effects: DrawingPictureEffect[]) => print(pictureBook({ effects }).book);

it('prints brightness, grey scale, black and white and duotone in the pixels', async () => {
	const bright = await printed([{ kind: 'luminance', brightness: 0.4 }]);
	expect(bright.reported).toBe(false);
	expect(bright.samples!.data[0]).toBeGreaterThan(150);
	const grey = await printed([{ kind: 'grayscale' }]);
	expect(grey.reported).toBe(false);
	expect([...grey.samples!.data]).toEqual([21, 21, 21, 255, 255, 255]);
	const black = await printed([{ kind: 'standard', name: 'biLevel', values: { threshold: 0.5 } }]);
	expect([...black.samples!.data]).toEqual([0, 0, 0, 255, 255, 255]);
	const duotone = await printed([
		{ kind: 'standard', name: 'duotone', colors: [srgb('000000'), srgb('0000FF')] },
	]);
	expect([...duotone.samples!.data]).toEqual([0, 0, 21, 0, 0, 255]);
	expect(duotone.reported).toBe(false);
});

it('makes the colour of Set Transparent Color transparent', async () => {
	const { samples, reported } = await printed([
		{ kind: 'standard', name: 'clrChange', colors: [srgb('FFFFFF'), srgb('FFFFFF', '0')] },
	]);
	expect(reported).toBe(false);
	expect([...samples!.alpha!.data]).toEqual([255, 0]);
});

it('adjusts a JPEG, also when the file is optimised for size', async () => {
	const jpeg = await encodeJpeg(400, 200, new Uint8Array(400 * 200 * 3).fill(200), 0.9);
	const { book } = pictureBook({ effects: [{ kind: 'grayscale' }] }, jpeg, 'image/jpeg');
	const full = await print(book);
	expect(full.reported).toBe(false);
	expect(full.page.images[0]).toMatchObject({ pixelWidth: 400 });
	const small = await print(book, { optimizeFor: 'minimumSize', targetPpi: 96 });
	expect(small.reported).toBe(false);
	expect(small.page.images[0]).toMatchObject({ pixelWidth: 80, pixelHeight: 40 });
});

it('prints a see-through picture and ignores what only describes the picture', async () => {
	const { bytes, reported } = await printed([
		{ kind: 'alphaModFix', amount: 0.5 },
		{ kind: 'unsupported', name: 'extLst' },
	]);
	expect(reported).toBe(false);
	expect(new TextDecoder('latin1').decode(bytes)).toMatch(/\/ca 0?\.5\b/);
});

it('reports an adjustment it cannot draw, and all of them in the Calc profile', async () => {
	expect((await printed([{ kind: 'unsupported', name: 'fillOverlay' }])).reported).toBe(true);
	const { book } = pictureBook({ effects: [{ kind: 'grayscale' }] });
	const calc = await print(book, { printProfile: 'calc' });
	expect(calc.reported).toBe(true);
	expect([...calc.samples!.data]).toEqual([100, 0, 0, 255, 255, 255]);
});

it('adjusts a picture inside a group too', async () => {
	const { book, edit } = pictureBook({ effects: [{ kind: 'grayscale' }] });
	edit.addShape(0, pictureAnchorAt({ row: 6, col: 1 }, 40, 40), {
		kind: 'preset',
		preset: 'rect',
		name: 'Box',
	});
	edit.groupDrawings(0, [0, 1], 'G');
	const { samples, reported } = await print(book);
	expect(reported).toBe(false);
	expect([...samples!.data]).toEqual([21, 21, 21, 255, 255, 255]);
});

const RED = { kind: 'solid', color: srgb('FF0000') } as const;
const SHADOW = {
	kind: 'outerShadow',
	blurRadiusEmu: 4 * 9525,
	distanceEmu: 5 * 9525,
	directionAngle: 45 * 60000,
	color: srgb('000000', '40000'),
} as const;
const GREEN = encodePng(1, 1, Uint8Array.of(0, 255, 0));

/** The page's operators, for what the reader does not report. */
async function drawnOperators(look: Partial<ImageObject>, bytes = GREEN) {
	const result = await print(pictureBook(look, bytes).book);
	const pdf = Buffer.from(result.bytes);
	const streams: string[] = [];
	for (let at = pdf.indexOf('stream\n'); at >= 0; at = pdf.indexOf('stream\n', at + 1)) {
		try {
			streams.push(inflateSync(pdf.subarray(at + 7)).toString('latin1'));
		} catch {
			// Not a compressed stream.
		}
	}
	return { ...result, content: streams.find((part) => / re\nW n/.test(part)) ?? '' };
}

it('clips a picture to its shape and draws the border along it', async () => {
	const { content, page, reported } = await drawnOperators({
		geometry: 'ellipse',
		line: { fill: RED, widthEmu: 19050, dash: 'dash' },
	});
	expect(reported).toBe(false);
	expect(page.images).toHaveLength(1);
	// Four curves for the clip and four for the border, which is dashed.
	expect(content.match(/ c\b/g)?.length).toBeGreaterThanOrEqual(8);
	expect(content).toMatch(/\[\d[\d. ]*\] 0 d/);
});

it('draws each band of a compound border outside the picture', async () => {
	const { content, reported } = await drawnOperators({
		line: {
			fill: { kind: 'solid', color: srgb('FF0000', '50000') },
			widthEmu: 57150,
			compound: 'dbl',
		},
	});
	expect(reported).toBe(false);
	// A 6 px line is two bands of 2 px, at 1 and 5 px outside the picture.
	expect(content.match(/\n2 w 0 J 0 j/g)).toHaveLength(2);
	expect(content).toMatch(/-5 -5 m/);
	expect(content).toMatch(/-1 -1 m/);
});

it('draws an outer shadow and a glow under the picture', async () => {
	const shadow = await drawnOperators({ frameEffects: [SHADOW], shadow: SHADOW });
	expect(shadow.reported).toBe(false);
	expect(shadow.page.images).toHaveLength(2);
	const [under, picture] = shadow.page.images;
	expect(under!.x + under!.width).toBeGreaterThan(picture!.x + picture!.width);
	const glow = await drawnOperators({
		frameEffects: [{ kind: 'glow', radiusEmu: 8 * 9525, color: srgb('00FF00') }],
	});
	expect(glow.reported).toBe(false);
	expect(glow.page.images).toHaveLength(2);
	expect(glow.page.images[0]!.x).toBeLessThan(glow.page.images[1]!.x);
});

it('honours the effects of a theme style and an empty effect list over it', async () => {
	const style = { effect: { idx: 3, color: srgb('000000') } } as NonNullable<ImageObject['style']>;
	expect((await drawnOperators({ style })).page.images.length).toBeGreaterThan(1);
	expect((await drawnOperators({ style, hasExplicitEffects: true })).page.images).toHaveLength(1);
});

it('reports soft edges, 3-D and the shadow of a picture that shows what is under it', async () => {
	const looks: Partial<ImageObject>[] = [
		{ frameEffects: [{ kind: 'softEdge', radiusEmu: 25400 }] },
		{ shape3d: { bevelTopType: 'circle' } },
		{ shadow: SHADOW, effects: [{ kind: 'alphaModFix', amount: 0.5 }] },
	];
	for (const look of looks) {
		const { reported, page } = await drawnOperators(look);
		expect(reported).toBe(true);
		expect(page.images).toHaveLength(1);
	}
	expect((await drawnOperators({ scene3d: { cameraPreset: 'orthographicFront' } })).reported).toBe(
		false,
	);
});

it('draws the gradient regions of an SVG picture as shadings', async () => {
	const svg =
		'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 2 1"><defs><linearGradient id="g"><stop offset="0" stop-color="#ff0000"/><stop offset="1" stop-color="#0000ff"/></linearGradient><pattern id="p" patternUnits="objectBoundingBox" patternContentUnits="objectBoundingBox" width="1" height="1"><path d="M 0 0 L 0 1 L 1 1 z" fill="url(#g)"/><path d="M 0 0 L 1 0 L 1 1 z" fill="url(#g)"/></pattern></defs><rect width="2" height="1" fill="url(#p)"/></svg>';
	const { book } = pictureBook({}, new TextEncoder().encode(svg), 'image/svg+xml');
	const { bytes, report } = await exportXlsxPdf(book);
	expect(report.notes.filter((note) => note.includes('SVG picture'))).toEqual([]);
	expect(new TextDecoder('latin1').decode(bytes).match(/\/ShadingType 2/g)).toHaveLength(2);
});
