import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { LayoutTableBox } from './result';

// Fixtures from `__fixtures__/table-word-layout/generate.py`, Letter with 1in margins (a text
// column of 9360 twips, 624 px), Calibri 11 and 108-twip cell margins unless the name says
// otherwise. Word 16's PDFs: an automatic-width table whose longest words do not fit keeps
// inside the text column, breaking them, and shares the room past the cell margins in proportion
// to those words; a table whose own width reaches the text column widens to them instead.
const root = new URL('../__fixtures__/table-word-layout/', import.meta.url);

async function columnWidths(name: string): Promise<number[]> {
	const { model } = await loadDocx(new Uint8Array(readFileSync(new URL(`${name}.docx`, root))));
	const result = layoutDocumentModel(model, {
		widthOf: (text) => text.length * 7,
		lineHeightOf: () => 18,
	});
	const table = result.pages[0]!.columns[0]!.blocks.find(
		(block): block is LayoutTableBox => block.kind === 'table',
	)!;
	return table.rows[0]!.geometry!.map((cell) => cell.widthPx);
}

const sum = (values: number[]) => values.reduce((acc, value) => acc + value, 0);
const MARGINS = (2 * 108) / 15;

describe('AutoFit tables whose longest words do not fit the text column', () => {
	// The cells' widths here run from the outer edge of one side border to the other, which Word
	// keeps inside the text column.
	const ROOM = 624;

	it.each(['p18-wide-autofit', 'q13-eight-words-tblw'])(
		'%s stays inside the text column',
		async (name) => {
			expect(sum(await columnWidths(name))).toBeCloseTo(ROOM, 0);
		},
	);

	it('q23: keeps 3 pt outer borders inside the text column', async () => {
		expect(sum(await columnWidths('q23-ratio-thick'))).toBeCloseTo(ROOM, 0);
	});

	it('q19: shares the room past the cell margins in proportion to the words (90 and 12)', async () => {
		const [a, b] = await columnWidths('q19-ratio-plain');
		expect(a! + b!).toBeCloseTo(ROOM, 0);
		expect((a! - MARGINS - 1 / 3) / (b! - MARGINS - 1 / 3)).toBeCloseTo(90 / 12, 1);
	});

	it('q17: keeps 720-twip cell margins whole and shares only the rest (90 and 6)', async () => {
		const [a, b] = await columnWidths('q17-ratio-wide-margins');
		expect(a! + b!).toBeCloseTo(ROOM, 0);
		expect((a! - 96 - 1 / 3) / (b! - 96 - 1 / 3)).toBeCloseTo(90 / 6, 0);
	});

	it('q08: a table whose tblW reaches the text column widens to its words', async () => {
		expect(sum(await columnWidths('q08-words-tblw-dxa'))).toBeGreaterThan(624 + 20);
	});
});
