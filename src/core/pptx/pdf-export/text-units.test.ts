import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { PptxHandler } from '../index';
import { exportPptxPdf } from './index';

it('writes native point sizes for PowerPoint titles and subtitles parsed in CSS pixels', async () => {
	const deck = new Uint8Array(
		await readFile(
			new URL('../__tests__/fixtures/corpus/smartart-chart-table-mix.pptx', import.meta.url),
		),
	);
	const presentation = await new PptxHandler().load(deck.buffer);
	const { bytes } = await exportPptxPdf(presentation, { slides: [0] });
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map(({ text, fontSize }) => [text.trim(), Math.round(fontSize)])).toEqual([
		['SmartArt, Chart & Table', 60],
		['Corpus Deck', 60],
		['Real PowerPoint COM-authored fixture', 24],
	]);
});

it('writes inherited table font sizes and positions text inside the cell margins', async () => {
	const deck = new Uint8Array(
		await readFile(
			new URL('../__tests__/fixtures/corpus/smartart-chart-table-mix.pptx', import.meta.url),
		),
	);
	const presentation = await new PptxHandler().load(deck.buffer);
	const table = presentation.slides[5]?.elements.find((element) => element.type === 'table');
	const cell = table?.tableData?.rows[0]?.cells[1];
	if (!table?.tableData || !cell) throw new Error('Expected the native sample table');
	expect(table.tableData.defaultCellFontSize).toBe(18);
	expect(cell.style?.fontSize).toBeUndefined();
	cell.style = { ...cell.style, fontSize: 21, marginLeft: 0, marginTop: 0 };
	const { bytes } = await exportPptxPdf(presentation, { slides: [5] });
	const page = await (await openPdf(bytes)).page(0);
	const cells = ['Metric', 'Target', 'Actual', 'NPS', '50', '62', 'Churn', '5%', '3.2%'];
	const tableLeft = (table.x * page.width) / presentation.width;
	const textByCell = new Map(
		page.spans.filter(({ x }) => x >= tableLeft).map((span) => [span.text, span]),
	);
	const defaultCell = textByCell.get('Metric');
	const overrideCell = textByCell.get('Target');
	expect(defaultCell?.x).toBeCloseTo(547.2, 1);
	expect(defaultCell?.y).toBeCloseTo(78, 1);
	expect(overrideCell?.x).toBeCloseTo(666.75, 1);
	expect(overrideCell?.y).toBeCloseTo(76.8, 1);
	expect(cells.map((text) => textByCell.get(text)?.fontSize)).toEqual([
		18, 21, 18, 18, 18, 18, 18, 18, 18,
	]);
});
