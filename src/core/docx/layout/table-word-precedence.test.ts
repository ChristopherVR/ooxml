import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { loadDocx, overridesTableStyleFontSizeAndJustification } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocumentModel } from './layout';
import type { LayoutTableBox } from './result';
import type { LayoutTable } from './input';
import { strongerBorder } from './adapt-table';

// Fixtures written by `__fixtures__/table-word-layout/generate.py` and measured with Word 16's own
// PDF export (`word-measurements.json`: each cell's text and the fill Word drew behind it).
const root = new URL('../__fixtures__/table-word-layout/', import.meta.url);
const word = JSON.parse(readFileSync(new URL('word-measurements.json', root), 'utf8')) as Record<
	string,
	{ text: string; leftPt: number; fill: string | null }[]
>;

async function table(name: string): Promise<LayoutTable> {
	const { model } = await loadDocx(new Uint8Array(readFileSync(new URL(`${name}.docx`, root))));
	const block = adaptDocumentModel(model).sections[0]!.blocks.find(
		(item): item is LayoutTable => item.kind === 'table',
	);
	if (!block) throw new Error(`${name} has no table`);
	return block;
}

const cellText = (cell: LayoutTable['rows'][number]['cells'][number]) =>
	cell.paragraphs.map((paragraph) => paragraph.runs.map((run) => run.text).join('')).join(' ');

describe('table style regions, measured against Word', () => {
	it.each([
		's02-corner-cells',
		's03-row-band-size-2',
		's04-col-band-size-2',
		's10-shading-precedence',
		's13-wholetable-region',
		's14-band-no-size',
		's16-both-bands-size-1',
		's24-corner-needs-both-edges',
	])('%s: every cell takes the fill Word draws', async (name) => {
		const laid = await table(name);
		const fills = new Map(
			laid.rows.flatMap((row) => row.cells.map((cell) => [cellText(cell), cell.shading])),
		);
		for (const measured of word[name]!) {
			// Words split over two lines in one cell are measured as two texts.
			if (!fills.has(measured.text)) continue;
			expect(fills.get(measured.text)?.toLowerCase() ?? null, `${name} ${measured.text}`).toBe(
				measured.fill,
			);
		}
	});

	it("s11: a region's vertical alignment applies to its cells", async () => {
		const laid = await table('s11-conditional-valign');
		expect(laid.rows.map((row) => row.cells.map((cell) => cell.verticalAlign ?? 'top'))).toEqual([
			['center', 'center', 'center'],
			['top', 'top', 'top'],
			['bottom', 'bottom', 'bottom'],
		]);
	});

	it("s12: a region's cell margins apply to its cells", async () => {
		const laid = await table('s12-conditional-cell-margins');
		// Word: first-row text at 108.3 pt, later rows at 77.7 pt (72 pt margin, 5.4 pt cell margin).
		expect(laid.rows[0]!.cells.map((cell) => cell.padding?.left)).toEqual([48, 48, 48]);
		expect(laid.rows[1]!.cells.map((cell) => cell.padding?.left)).toEqual([7.2, 7.2, 7.2]);
	});

	it('s09/s22: the style gives the indent and alignment of a table that sets none', async () => {
		// Word: text at 126.3 pt, the 72 pt margin plus the style's 36 pt indent and 18 pt margin.
		const indented = await table('s09-style-indent-margins');
		expect(indented.indentPx).toBe(48);
		expect(indented.rows[0]!.cells[0]!.padding?.left).toBe(24);
		expect((await table('s22-style-jc-center')).alignment).toBe('center');
	});

	it("s06: a region's cell border wins over the table's own inside border", async () => {
		const laid = await table('s06-direct-borders-vs-style-cell-borders');
		// Word draws the first row's bottom edge as the style's 3 pt red line, the rest green.
		expect(laid.rows[0]!.cells.map((cell) => cell.borders?.bottom?.color)).toEqual([
			'#FF0000',
			'#FF0000',
			'#FF0000',
		]);
		expect(laid.rows[1]!.cells.map((cell) => cell.borders?.bottom?.color)).toEqual([
			'#00FF00',
			'#00FF00',
			'#00FF00',
		]);
	});

	it('s07: conflicting edges go to the heavier, then the earlier style, then the darker colour', async () => {
		const laid = await table('s07-border-conflicts');
		const shared = laid.rows.map((row) => {
			const edge = row.cells[0]!.borders?.right;
			return edge && `${edge.style} ${edge.color}`;
		});
		expect(shared.slice(0, 6)).toEqual([
			'solid #FF0000',
			'solid #0000FF',
			'solid #FF0000',
			'solid #00FF00',
			'double #0000FF',
			'solid #FF0000',
		]);
		const red = { widthPx: 1, style: 'solid', color: '#FF0000' } as const;
		const blue = { ...red, color: '#0000FF' };
		expect(strongerBorder(blue, red)).toBe(red);
		expect(strongerBorder({ ...red, style: 'dashed' }, blue)).toBe(blue);
	});
});

describe('overrideTableStyleFontSizeAndJustification', () => {
	it('is on when absent in compatibility mode 15 and off before it', () => {
		const effective = overridesTableStyleFontSizeAndJustification;
		expect(effective({ compatibilityMode: 15 })).toBe(true);
		expect(effective({ compatibilityMode: 14 })).toBe(false);
		expect(effective({})).toBe(false);
		expect(
			effective({ compatibilityMode: 15, overrideTableStyleFontSizeAndJustification: false }),
		).toBe(false);
		expect(
			effective({ compatibilityMode: 14, overrideTableStyleFontSizeAndJustification: true }),
		).toBe(true);
	});
});

async function laidOut(name: string): Promise<LayoutTableBox> {
	const { model } = await loadDocx(new Uint8Array(readFileSync(new URL(`${name}.docx`, root))));
	const result = layoutDocumentModel(model, {
		widthOf: (text) => text.length * 7,
		lineHeightOf: () => 18,
	});
	const table = result.pages[0]!.columns[0]!.blocks.find(
		(block): block is LayoutTableBox => block.kind === 'table',
	);
	if (!table) throw new Error(`${name} has no table`);
	return table;
}

describe('table text against its borders, measured against Word', () => {
	it("s18: every cell's text sits below the row's widest top edge", async () => {
		// Word: c10, c11 and c12 share a baseline under the 3 pt edge, though c11's own edge is 1.5 pt.
		const row = (await laidOut('s18-direct-cell-vs-cond-cell')).rows[1]!;
		const tops = row.cells.map((cell) => cell[0]!.yPx);
		expect(new Set(tops).size).toBe(1);
	});
});
