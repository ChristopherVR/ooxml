// Turned, mirrored and cropped pictures (ODF 1.3 Part 3: 19.228 `draw:transform`, 20.179
// `fo:clip`, 20.345 `style:mirror`).
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { encodeBase64 } from '../../digest/index';
import { encodePng } from '../../drawingml/raster-encode';
import { EMU_PER_POINT } from '../../units/constants';
import { createEditSession } from '../edit/session';
import { anchorToPixelBox, pictureAnchorAt } from '../layout/anchors';
import { createGridMetrics } from '../layout/metrics';
import type { ImageObject, Workbook } from '../model';
import { createWorkbook } from '../workbook';
import { loadFlatOds, loadOds, saveFlatOds, saveOds } from './index';
import { odsPackage, table } from './test-support';

/** 96 by 48 pixels, so 72 by 36 points at the usual density. */
const PNG = encodePng(96, 48, new Uint8Array(96 * 48 * 3).fill(120));
const LOST =
	'Some pictures are saved in .ods without their borders, effects and colour adjustments.';
const APPROXIMATE = 'Some drawing effects or transforms may differ.';

function pictureBook(look: Partial<ImageObject>): Workbook {
	const book = createWorkbook();
	const edit = createEditSession(book, { recalc: false });
	edit.addImage(0, PNG, 'image/png', pictureAnchorAt({ row: 6, col: 3 }, 120, 60));
	Object.assign(book.sheets[0]!.drawings[0]!, look);
	return book;
}
const picture = (book: Workbook) => book.sheets[0]!.drawings[0] as ImageObject;
const boxOf = (book: Workbook) => {
	const sheet = book.sheets[0]!;
	const metrics = createGridMetrics(sheet, { zoom: 100 });
	return anchorToPixelBox(sheet, picture(book).anchor, metrics);
};

async function saved(book: Workbook) {
	let lost: string[] = [];
	const onLoss = (messages: string[]) => (lost = messages);
	const packaged = await saveOds(book, { onLoss });
	const flat = await saveFlatOds(book);
	const content = await (await JSZip.loadAsync(packaged)).file('content.xml')!.async('string');
	return { lost, content, copies: [await loadOds(packaged), await loadFlatOds(flat)] };
}

/** A sheet of one picture with this frame, read from hand-written XML. */
async function read(frame: string, graphic = '') {
	const image = `<draw:image><office:binary-data>${encodeBase64(PNG)}</office:binary-data></draw:image>`;
	const book = await loadOds(
		await odsPackage({
			automatic: `<style:style style:name="g" style:family="graphic"><style:graphic-properties${graphic}/></style:style>`,
			body: table(
				`<table:shapes><draw:frame draw:style-name="g" svg:width="72pt" svg:height="36pt"${frame}>${image}</draw:frame></table:shapes>`,
			),
		}),
	);
	const warned = book.warnings.includes(APPROXIMATE);
	return { book, image: picture(book), warned };
}

describe('OpenDocument pictures', () => {
	it.each([30, 90, 200, 315])('keeps a turn of %d degrees and the place', async (rotation) => {
		const book = pictureBook({ rotation });
		const { lost, copies } = await saved(book);
		expect(lost).not.toContain(LOST);
		const before = boxOf(book);
		for (const copy of copies) {
			expect(picture(copy).rotation).toBeCloseTo(rotation, 3);
			const after = boxOf(copy);
			for (const side of ['x', 'y', 'w', 'h'] as const)
				expect(Math.abs(after[side] - before[side])).toBeLessThan(1);
		}
	});

	it('keeps mirroring and a crop, also of a turned picture', async () => {
		const crop = { cropLeft: 0.25, cropTop: 0.1, cropBottom: -0.05 };
		const book = pictureBook({ crop, flipH: true, flipV: true, rotation: 45 });
		const { lost, content, copies } = await saved(book);
		expect(lost).not.toContain(LOST);
		expect(content).toContain('style:mirror="vertical horizontal"');
		// Top, right, bottom and left of a picture of 72 by 36 points.
		expect(content).toContain('fo:clip="rect(3.6pt, 0pt, -1.8pt, 18pt)"');
		for (const copy of copies)
			expect(picture(copy)).toMatchObject({ crop, flipH: true, flipV: true, rotation: 45 });
	});

	it('writes a plain picture as before', async () => {
		const book = pictureBook({
			layout: { rotWithShape: true, fillRect: { l: 0, t: 0, r: 0, b: 0 } },
		});
		const { lost, content } = await saved(book);
		expect(lost).not.toContain(LOST);
		expect(content).toMatch(/<draw:frame[^>]* svg:x="[\d.]+pt" svg:y="[\d.]+pt" svg:width="90pt"/);
		expect(content).not.toMatch(/draw:transform|fo:clip|style:mirror/);
	});

	it('still reports borders, adjustments and a crop that leaves nothing', async () => {
		for (const look of [
			{ line: { widthEmu: 12_700 } },
			{ effects: [{ kind: 'grayscale' }] },
			{ crop: { cropLeft: 0.6, cropRight: 0.5 } },
			{ layout: { tile: {} } },
		] as Partial<ImageObject>[])
			expect((await saved(pictureBook(look))).lost).toContain(LOST);
	});

	it('reads a transform that turns counterclockwise and then moves', async () => {
		const { book, image } = await read(' draw:transform="rotate(1.5707963) translate(50pt 100pt)"');
		expect(image.rotation).toBeCloseTo(270, 3);
		const { x, y, w, h } = boxOf(book);
		// Its centre is at 68 by 64 points.
		const centre = [x + w / 2, y + h / 2].map((value) => (value * 72) / 96);
		expect(centre[0]).toBeCloseTo(68, 0);
		expect(centre[1]).toBeCloseTo(64, 0);
		expect((w * 72) / 96).toBeCloseTo(72, 0);
	});

	it('reads a transform that only moves, and one that mirrors', async () => {
		const moved = await read(' draw:transform="translate(20pt 30pt)"');
		expect(moved.image.anchor.from.colOffset).toBe(20 * EMU_PER_POINT);
		expect(moved.image.rotation).toBeUndefined();
		const mirrored = await read(
			' draw:transform="scale(1 -1) translate(0pt 60pt)"',
			' style:mirror="vertical"',
		);
		// Mirrored twice.
		expect(mirrored.image.flipV).toBeUndefined();
	});

	it('takes the empty crop and neutral values applications write', async () => {
		const { image, warned } = await read(
			' svg:x="1pt" svg:y="1pt"',
			' draw:stroke="none" draw:fill="none" fo:clip="rect(0cm, 0cm, 0cm, 0cm)" style:mirror="none" draw:luminance="0%" draw:gamma="100%" draw:image-opacity="100%" draw:color-mode="standard"',
		);
		expect(image.crop).toBeUndefined();
		expect(image.flipH).toBeUndefined();
		expect(warned).toBe(false);
	});

	it.each([
		'rect(1pt, 2pt, 3pt)',
		'rect(1pt, 2pt, 3pt, 4)',
		'rect(0pt, 40pt, 0pt, 40pt)',
		'rect(1e300pt, 0pt, 0pt, 0pt)',
		`rect(${'1pt, '.repeat(5000)}1pt)`,
		'url(file:///etc/passwd)',
	])('ignores a crop it cannot read (%#)', async (clip) => {
		const { image } = await read(' svg:x="1pt" svg:y="1pt"', ` fo:clip="${clip}"`);
		expect(image.kind).toBe('image');
		expect(image.crop).toBeUndefined();
	});

	it('leaves a skewed picture upright', async () => {
		const { image } = await read(' svg:x="4pt" draw:transform="matrix(1 0 1 1 0 0)"');
		expect(image.rotation).toBeUndefined();
		expect(image.anchor.from.colOffset).toBe(4 * EMU_PER_POINT);
	});
});
