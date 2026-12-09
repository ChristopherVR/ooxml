import { describe, expect, it } from 'vitest';
import { createDocument, signedTwips, twips, type DocumentModel, type Table } from '../index';
import { createFakeMeasurer, layoutDocumentModel } from './index';

const measurer = createFakeMeasurer();
// A fixed table at 100 % (or 80 %) of a 624 px (9360 twip) text column, with a 6000 twip grid
// and the default 108 twip cell margins.
const tableWidth = (compatibilityMode: number, widthPercent = 1, indent = true) => {
	const table: Table = {
		type: 'table',
		id: 't',
		layout: 'fixed',
		widthPercent,
		...(indent ? { indentTwips: signedTwips(0) } : {}),
		grid: [twips(3000), twips(3000)],
		rows: [
			[
				{
					paragraphs: [{ type: 'paragraph', id: 'a', runs: [{ text: 'a' }] }],
					widthTwips: twips(3000),
				},
				{
					paragraphs: [{ type: 'paragraph', id: 'b', runs: [{ text: 'b' }] }],
					widthTwips: twips(3000),
				},
			],
		],
	};
	const model: DocumentModel = {
		...createDocument(),
		compatibilityMode,
		blocks: [table],
	};
	const box = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks[0]!;
	if (box.kind !== 'table') throw new Error('Expected a table');
	const geometry = box.rows[0]!.geometry!;
	return geometry.at(-1)!.xPx + geometry.at(-1)!.widthPx - geometry[0]!.xPx;
};

describe('a fixed table with a percentage width', () => {
	// R-pct-fixe-15 D/J: Word scales the authored grid to the share of the text column (minus the
	// half outer strokes the percentage width keeps inside it).
	it('scales its grid to the share of the column from mode 15', () => {
		expect(tableWidth(15)).toBeCloseTo((9360 - 8) / 15);
		expect(tableWidth(15, 0.8)).toBeCloseTo((0.8 * (9360 - 8)) / 15);
	});
	// R-pct-fixe-11 A-D, J, M-87: before mode 15 the share is of the column plus the outer cell
	// margins, so the cells' text spans it.
	it('takes the share of the column plus the outer cell margins before mode 15', () => {
		expect(tableWidth(11)).toBeCloseTo((9360 + 216) / 15);
		expect(tableWidth(11, 0.8)).toBeCloseTo((0.8 * (9360 + 216)) / 15);
		expect(tableWidth(11, 1, false)).toBeCloseTo((9360 + 216) / 15);
	});
});
