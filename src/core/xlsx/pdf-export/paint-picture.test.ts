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
