import { expect, it } from 'vitest';
import { drawSvgLayers, parseSvgMarkup, PDF_SVG_NOTES, PdfVectorPage } from './index';

const svg = async (body: string) =>
	(await parseSvgMarkup(`<svg xmlns="http://www.w3.org/2000/svg">${body}</svg>`))!;
const draw = async (body: string) => {
	const page = new PdfVectorPage(100, 100);
	const drawn = drawSvgLayers(page, await svg(body), new Map());
	return { page, ...drawn };
};
const tile = (content: string) =>
	`<defs><pattern id="p" data-tile="" width="9" height="9"><g>${content}</g></pattern></defs>`;
const SHAPE = '<path d="M0 0h1v1z" fill="url(#p)"/>';

it('records the tile of a pattern once for all shapes it fills', async () => {
	const { page, omitted } = await draw(tile('<rect width="5" height="5"/>') + SHAPE.repeat(3));
	expect(omitted).toEqual([]);
	const tiles = [...page.patterns.values()].map((pattern) => 'tile' in pattern && pattern.tile);
	expect(tiles).toHaveLength(3);
	expect(new Set(tiles).size).toBe(1);
});

it('counts a tile of a message for every shape it fills', async () => {
	const { page, omitted } = await draw(
		tile('<rect width="5" height="5"/>'.repeat(1000)) + SHAPE.repeat(1000),
	);
	// A thousand shapes and as many operators: at most 250,000 in a drawing.
	expect(page.patterns.size).toBeGreaterThan(50);
	expect(page.patterns.size).toBeLessThanOrEqual(250);
	expect(omitted.length + page.patterns.size).toBe(1000);
});

it('places patterns in the space of the group they are drawn in, and after it on the page', () => {
	const page = new PdfVectorPage(100, 100);
	const pattern = new PdfVectorPage(9, 9);
	const mask = page.drawnMask(true, () => page.op('0 0 1 1 re f'));
	const places: (readonly number[])[] = [];
	const fill = () => {
		page.fillPattern(pattern);
		places.push([...page.patterns.values()].at(-1)!.matrix);
	};
	page.concat([2, 0, 0, 2, 0, 0]);
	fill();
	page.maskedGroup([0, 0, 9, 9], mask, () => {
		page.concat([1, 0, 0, 1, 5, 0]);
		fill();
		expect(page.currentTransform()).toEqual([2, 0, 0, 2, 10, 0]);
		page.maskedGroup([0, 0, 9, 9], mask, () => {
			page.concat([3, 0, 0, 3, 0, 0]);
			fill();
		});
		page.concat([1, 0, 0, 1, 0, 7]);
		fill();
	});
	fill();
	expect(places).toEqual([
		[2, 0, 0, 2, 0, 0],
		[1, 0, 0, 1, 5, 0],
		[3, 0, 0, 3, 0, 0],
		[1, 0, 0, 1, 5, 7],
		[2, 0, 0, 2, 0, 0],
	]);
	expect(page.currentTransform()).toEqual([2, 0, 0, 2, 0, 0]);
});

it('leaves out a mask that it does not draw exactly, and says so', async () => {
	const masked = (gradient: string) =>
		draw(`<defs>${gradient}<mask id="m" data-mask="luminance" width="9" height="9">
<rect width="9" height="9" fill="url(#g)"/></mask></defs><rect width="9" height="9" mask="url(#m)"/>`);
	const stops = '<stop stop-color="#fff"/><stop offset="1" stop-color="#fff"/>';
	const exact = await masked(`<linearGradient id="g">${stops}</linearGradient>`);
	expect(exact.page.groups.size).toBe(1);
	expect(exact.notes).toEqual([]);
	for (const gradient of [
		`<radialGradient id="g" spreadMethod="reflect">${stops}</radialGradient>`,
		`<radialGradient id="g" fx="2">${stops}</radialGradient>`,
		`<linearGradient id="g" x2="0">${stops}</linearGradient>`,
	]) {
		const { page, notes } = await masked(gradient);
		expect(page.groups.size).toBe(0);
		expect(page.content).toContain('\nf\n');
		expect(notes).toEqual([PDF_SVG_NOTES.reflectionDropped]);
	}
});

it('says what is simplified in the tile of a message', async () => {
	const { notes } = await draw(
		`<defs><linearGradient id="g"><stop/></linearGradient></defs>${tile('<path d="M0 0h9v9" stroke="url(#g)"/>')}${SHAPE}`,
	);
	expect(notes).toEqual([PDF_SVG_NOTES.gradientOutlineFlat]);
});
