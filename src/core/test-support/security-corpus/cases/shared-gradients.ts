// What gradients cost to check and to write grows with the different ones, never with uses times stops.
import {
	buildVectorPdf,
	drawSvgSubtree,
	parseSvgMarkup,
	PdfVectorPage,
} from '../../../pdf/write/index';
import { parseVsdx } from '../../../visio';
import { cell, fixture, shape } from '../../../visio/test-fixtures';
import { assertViewableDocument } from '../../../visio/ui';
import type { SecurityCase } from '../case';

/** A page of shapes filled with a gradient from the color `color` gives for each to white. */
async function viewable(shapes: number, color: (index: number) => number): Promise<boolean> {
	const stop = (index: number, value: string) =>
		`<Row IX="${index}">${cell('GradientStopColor', value)}${cell('GradientStopColorTrans', 0)}${cell('GradientStopPosition', index)}</Row>`;
	const box = cell('Width', 1) + cell('Height', 1) + cell('FillPattern', 1);
	const on =
		cell('FillGradientEnabled', 1) + cell('FillGradientDir', 0) + cell('FillGradientAngle', 0);
	const contents = Array.from({ length: shapes }, (_, index) => {
		const from = `#${color(index).toString(16).padStart(6, '0')}`;
		const stops = `<Section N="FillGradient">${stop(0, from)}${stop(1, '#ffffff')}</Section>`;
		const settings = cell('RotateGradientWithShape', 1) + cell('UseGroupGradient', 0);
		return shape(String(index + 1), box + on + settings + stops);
	}).join('');
	const bytes = await fixture({
		pages: [{ id: '0', contents: `<Shapes>${contents}</Shapes>` }],
	});
	try {
		assertViewableDocument(await parseVsdx(bytes, { maxShapes: shapes }));
		return true;
	} catch {
		return false;
	}
}

/** Draws `shapes` squares filled with the gradient `g0` and says how long the PDF is. */
async function pdfLength(gradients: string, shapes: number): Promise<number> {
	const body = '<path d="M0 0h9v9Z" fill="url(#g0)"/>'.repeat(shapes);
	const root = await parseSvgMarkup(
		`<svg xmlns="http://www.w3.org/2000/svg"><defs>${gradients}</defs>${body}</svg>`,
	);
	const page = new PdfVectorPage(10, 10);
	drawSvgSubtree(page, root!, new Map());
	return buildVectorPdf([page]).length;
}

const STOPS = Array.from(
	{ length: 256 },
	(_, at) => `<stop offset="${at / 255}" stop-color="rgb(${at},0,0)"/>`,
).join('');

export const cases: readonly SecurityCase[] = [
	{
		name: 'equal gradients count once, and too many different ones are still refused',
		limits: { ms: 6_000, heapMb: 512 },
		run: async () => ({
			shared: await viewable(2_000, () => 0),
			different: await viewable(2_000, (index) => index),
		}),
		expected: { shared: true, different: false },
	},
	{
		name: 'shapes that share a list of colors do not each write it to a PDF',
		limits: { ms: 6_000, heapMb: 256 },
		run: async () => ({
			small:
				(await pdfLength(
					`<linearGradient id="g0" href="#g1"/><linearGradient id="g1">${STOPS}</linearGradient>`,
					2_000,
				)) < 1_000_000,
		}),
		expected: { small: true },
	},
	{
		name: 'a long chain of linked gradients is not followed for every shape',
		limits: { ms: 3_000, heapMb: 256 },
		run: async () => {
			const links = Array.from(
				{ length: 2_000 },
				(_, at) => `<linearGradient id="g${at}" href="#g${at + 1}"/>`,
			).join('');
			const list = `<linearGradient id="g2000">${STOPS}</linearGradient>`;
			return { small: (await pdfLength(links + list, 200)) < 100_000 };
		},
		expected: { small: true },
	},
];
