import { describe, expect, it } from 'vitest';
import type { PptxElement } from '../core/types/elements';
import type { PptxData } from '../core/types/presentation';
import { exportPptxPdf } from '../pdf-export';
import { exportDeckSvg } from './deck-svg';

const THEME = {
	dk1: '#000000',
	lt1: '#FFFFFF',
	tx1: '#000000',
	bg1: '#FFFFFF',
	accent1: '#336699',
};
/** The second line and fill are what the themed table styles point to. */
const formatScheme = {
	lineStyles: [1, 2, 3].map((width) => ({
		width,
		color: '#123456',
		rawNode: { 'a:solidFill': { 'a:schemeClr': { '@_val': 'phClr' } } },
	})),
	fillStyles: [1, 2, 3].map(() => ({ kind: 'solid', color: '#ABCDEF' })),
	effectStyles: [],
	backgroundFillStyles: [],
};
const PIXEL =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

function deck(element: object): PptxData {
	const slide = {
		id: 's',
		rId: 'rId1',
		slideNumber: 1,
		elements: [{ id: 'e', x: 0, y: 0, width: 100, height: 60, ...element } as PptxElement],
	};
	return {
		slides: [slide],
		width: 320,
		height: 200,
		themeColorMap: THEME,
		theme: { formatScheme },
	} as unknown as PptxData;
}
const draw = async (element: object) => (await exportDeckSvg(deck(element))).svgs[0]!;

const table = (tableStyleId: string) => ({
	type: 'table',
	tableData: {
		tableStyleId,
		firstRowHeader: true,
		bandedRows: true,
		columnWidths: [1],
		rows: ['Head', 'one', 'two'].map((text) => ({ height: 20, cells: [{ text }] })),
	},
});

describe('what the slide SVG draws when the file leaves it to PowerPoint', () => {
	it('fills the header and draws the theme lines of a built-in table style', async () => {
		const svg = await draw(table('{69012ECD-51FC-41F1-AA8D-1B2483CD663E}'));
		expect(svg).toContain('fill="#336699"');
		// The outline, and a line above and below the first of the two banded rows.
		expect(svg.match(/<line [^>]*stroke="#336699" stroke-width="1"/gu)).toHaveLength(10);
	});

	it('draws the background a built-in table style takes from the theme', async () => {
		const svg = await draw(table('{D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7}'));
		expect(svg).toMatch(/<rect width="100" height="[\d.]+" fill="#ABCDEF"/u);
	});

	it('rounds the corners of an outline that names no join', async () => {
		const outlined = (lineJoin?: string) =>
			draw({
				type: 'shape',
				shapeType: 'triangle',
				shapeStyle: { strokeColor: '#336699', strokeWidth: 6, lineJoin },
			});
		expect(await outlined()).toContain('stroke-linejoin="round"');
		expect(await outlined('miter')).toContain('stroke-linejoin="miter"');
	});

	it('repeats a tiled picture', async () => {
		const picture = { type: 'picture', imageData: PIXEL };
		const tiled = await draw({ ...picture, tileScaleX: 4, tileScaleY: 4 });
		expect(tiled).toContain('<pattern');
		expect(tiled).toMatch(/<rect width="100" height="60" fill="url\(#[\w-]+_tile\)"/u);
		expect(await draw(picture)).not.toContain('<pattern');
	});

	it('says that a tiled picture it cannot repeat is stretched', async () => {
		const picture = { type: 'picture', imageData: 'data:image/png;base64,AAAA', tileScaleX: 1 };
		const { warnings } = await exportDeckSvg(deck(picture));
		expect(warnings.map(({ message }) => message)).toEqual(['A tiled picture is stretched.']);
		const { report } = await exportPptxPdf(deck(picture));
		expect(report.notes).toEqual(['A tiled picture is stretched.']);
		const repeated = await exportPptxPdf(deck({ ...picture, imageData: PIXEL }));
		expect(repeated.report.notes).toEqual([]);
	});

	it('names fonts that stand in for the font of a SmartArt drawing', async () => {
		const svg = await draw({
			type: 'smartArt',
			smartArtData: {
				nodes: [],
				drawingShapes: [
					{
						id: 'one',
						shapeType: 'rect',
						x: 0,
						y: 0,
						width: 80,
						height: 40,
						text: 'Words',
						fontFamily: 'Aptos',
					},
				],
			},
		});
		expect(svg).toMatch(/font-family="(?:&quot;)?Aptos(?:&quot;)?, [^"]+sans-serif"/u);
	});
});
