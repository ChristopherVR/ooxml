import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { PdfDocument } from '../../pdf/document';
import { isDict, PdfStream } from '../../pdf/objects';
import { at } from '../test-support/access';
import { PptxHandler } from '../index';
import { exportPptxPdf } from './index';

async function fixture(name: string) {
	return new Uint8Array(
		await readFile(new URL(`./__fixtures__/shape-issues/${name}.pptx`, import.meta.url)),
	);
}

async function exportDeck(source: Uint8Array<ArrayBuffer>) {
	const handler = new PptxHandler();
	try {
		const data = await handler.load(source.buffer);
		const result = await exportPptxPdf(data);
		expect(result.report.omitted).toEqual([]);
		return result.bytes;
	} finally {
		handler.dispose();
	}
}

async function exportFixture(name: string) {
	return exportDeck(await fixture(name));
}

it.each(['custom-geometry-path-size', 'custom-geometry-path-size-control'])(
	'exports the triangle and cutout frame at the authored scale in %s (#666)',
	async (name) => {
		const bytes = await exportFixture(name);
		const pdf = await openPdf(bytes);
		expect(pdf.pageCount).toBe(2);
		const { paths = [] } = await pdf.page(0);
		expect(paths).toHaveLength(1);
		expect(paths[0]).toMatchObject({ x0: 72, y0: 36, x1: 360, y1: 252, fill: '#1f4e79' });
		const { rules } = await pdf.page(1);
		expect(rules.filter((rule) => rule.color === '#c00000')).toMatchObject([
			{ x0: 0, y0: 0, x1: 720, y1: 405 },
			{ x0: 40.5, y0: 40.5, x1: 679.5, y1: 364.5 },
		]);
		const document = await PdfDocument.open(bytes);
		const contents = await document.resolve(at(document.pages, 1).dict.get('Contents'));
		if (!(contents instanceof PdfStream)) throw new Error('Expected the drawing stream');
		expect(new TextDecoder().decode(await document.streamBytes(contents))).toMatch(/\bf\*/);
	},
);

it('uses shape coordinates for a custom path with omitted dimensions (#666)', async () => {
	const zip = await JSZip.loadAsync(await fixture('custom-geometry-path-size'));
	const slidePath = 'ppt/slides/slide1.xml';
	const xml = await zip.file(slidePath)?.async('string');
	if (!xml) throw new Error('Expected the first fixture slide');
	const edited = xml.replace(/(<a:path )w="3657600" h="2743200"/, '<a:path');
	expect(edited).not.toBe(xml);
	zip.file(slidePath, edited);
	const deck = new Uint8Array(await zip.generateAsync({ type: 'uint8array' }));
	const pdf = await openPdf(await exportDeck(deck));
	const { paths } = await pdf.page(0);
	expect(at(paths, 0)).toMatchObject({ x0: 72, y0: 36, x1: 360, y1: 252 });
});

it('draws the sharp and soft shadows behind their rectangles (#669)', async () => {
	const pdf = await openPdf(await exportFixture('outer-shadow'));
	const { images, rules } = await pdf.page(0, { images: true });
	expect(images).toHaveLength(2);
	const sharp = at(images, 0);
	const soft = at(images, 1);
	expect(sharp.x).toBeCloseTo(44.11, 1);
	expect(sharp.y).toBeCloseTo(44.11, 1);
	expect(sharp.width).toBeCloseTo(180.75, 1);
	expect(soft.x).toBeLessThan(240);
	expect(soft.y + soft.height).toBeGreaterThan(198);
	expect(rules.filter((rule) => rule.color === '#ffffff').map((rule) => rule.x0)).toEqual([
		36, 252, 468,
	]);
});

it('writes coloured repeating tiles for the background and both patterned shapes (#672)', async () => {
	const bytes = await exportFixture('pattern-fill');
	const geometry = await openPdf(bytes);
	const [background, shapes] = await Promise.all([geometry.page(0), geometry.page(1)]);
	expect(background.rules.filter((rule) => rule.patternFill)).toMatchObject([
		{ x0: 0, y0: 0, x1: 720, y1: 405 },
	]);
	expect(shapes.rules.filter((rule) => rule.patternFill)).toMatchObject([
		{ x0: 72, y0: 36, x1: 324, y1: 216 },
		{ x0: 360, y0: 36, x1: 612, y1: 216 },
	]);
	const pdf = await PdfDocument.open(bytes);
	for (const [index, secondColor] of [
		[0, '1 1 1'],
		[1, '1 1 0'],
	] as const) {
		const resources = at(pdf.pages, index).resources.get('Pattern');
		if (!isDict(resources)) throw new Error('Expected a page pattern resource dictionary');
		expect(resources.size).toBe(index + 1);
		const [first] = resources.values();
		const tile = await pdf.resolve(first);
		if (!(tile instanceof PdfStream)) throw new Error('Expected a tiling pattern stream');
		expect(tile.dict.get('PatternType')).toBe(1);
		expect(tile.dict.get('XStep')).toBe(8);
		const drawing = new TextDecoder().decode(await pdf.streamBytes(tile));
		expect(drawing).toContain(`${secondColor} rg`);
		expect(drawing).toMatch(index === 0 ? /0\.121569 .* rg/ : /0\.752941 0 0 rg/);
	}
});

it('uses the default and explicit rounded-rectangle radii (#673)', async () => {
	const pdf = await openPdf(await exportFixture('round-rect'));
	const { paths = [] } = await pdf.page(0);
	expect(paths).toHaveLength(3);
	for (const [index, radius] of [24, 4.608, 43.2].entries()) {
		const path = at(paths, index);
		const start = at(path.segments, 0);
		if (start.op !== 'M') throw new Error('Expected the top edge of the rounded rectangle');
		expect(start.x - path.x0).toBeCloseTo(radius, 2);
		expect(path.segments.filter((segment) => segment.op === 'C')).toHaveLength(4);
	}
});
