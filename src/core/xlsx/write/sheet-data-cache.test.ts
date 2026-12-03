import { describe, expect, it, vi } from 'vitest';
import { putCell } from '../cells';
import type { Worksheet } from '../model';
import { createWorksheet } from '../workbook';
import { sheetDataXml, type CellWriteContext } from './sheet-data';
import { reusableSheetDataXml } from './sheet-data-cache';
import { SharedStringTable } from './shared-strings';

const ROWS = 300;
const COLS = 10;
const TEXT_COLS = 4;

function makeSheet(): Worksheet {
	const sheet = createWorksheet('S', 1);
	for (let r = 0; r < ROWS; r++)
		for (let c = 0; c < COLS; c++)
			putCell(
				sheet,
				r,
				c,
				c < TEXT_COLS
					? { value: `text ${(r * (c + 1)) % 37}`, styleId: c % 2 }
					: { value: r * c + 0.5 },
			);
	return sheet;
}

function context(strings = new SharedStringTable()): CellWriteContext {
	return { strings, styleCount: 4, headerText: new Map() };
}

/** What a write without the cache produces, with the table state it leaves behind. */
function fresh(sheet: Worksheet, seed: string[] = []) {
	const ctx = context();
	for (const text of seed) ctx.strings.id(text);
	const xml = sheetDataXml(ctx, sheet);
	return { xml, strings: ctx.strings.xml() };
}

describe('reusable sheet data with text cells', () => {
	it('reuses the cell XML and replays only the distinct strings', () => {
		const sheet = makeSheet();
		reusableSheetDataXml(context(), sheet);
		const ctx = context();
		const intern = vi.spyOn(ctx.strings, 'id');
		const xml = reusableSheetDataXml(ctx, sheet);
		const distinct = new Set<string>();
		for (const row of sheet.rows.values())
			for (const cell of row.values()) if (typeof cell.value === 'string') distinct.add(cell.value);
		expect(intern).toHaveBeenCalledTimes(distinct.size);
		expect(distinct.size).toBeLessThan(ROWS * TEXT_COLS);
		expect({ xml, strings: ctx.strings.xml() }).toEqual(fresh(sheet));
	});

	it('rewrites the sheet when a text cell or a style changes', () => {
		const sheet = makeSheet();
		reusableSheetDataXml(context(), sheet);
		putCell(sheet, 5, 1, { value: 'a brand new text' });
		let ctx = context();
		expect(reusableSheetDataXml(ctx, sheet)).toBe(fresh(sheet).xml);
		expect(ctx.strings.xml()).toBe(fresh(sheet).strings);
		putCell(sheet, 6, 2, { value: 'text 3', styleId: 3 });
		ctx = context();
		expect(reusableSheetDataXml(ctx, sheet)).toBe(fresh(sheet).xml);
		putCell(sheet, 7, 2, { value: 12 });
		ctx = context();
		expect(reusableSheetDataXml(ctx, sheet)).toBe(fresh(sheet).xml);
		expect(ctx.strings.xml()).toBe(fresh(sheet).strings);
	});

	it('falls back when earlier sheets moved the shared string ids', () => {
		const sheet = makeSheet();
		reusableSheetDataXml(context(), sheet);
		const ctx = context();
		ctx.strings.id('from an earlier sheet');
		const xml = reusableSheetDataXml(ctx, sheet);
		const expected = fresh(sheet, ['from an earlier sheet']);
		expect(xml).toBe(expected.xml);
		expect(ctx.strings.xml()).toBe(expected.strings);
	});

	it('does not cache a sheet with rich text', () => {
		const sheet = makeSheet();
		putCell(sheet, 0, 0, { value: 'rich', richText: [{ text: 'rich' }] });
		reusableSheetDataXml(context(), sheet);
		putCell(sheet, 1, 1, { value: 'changed' });
		const ctx = context();
		expect(reusableSheetDataXml(ctx, sheet)).toBe(fresh(sheet).xml);
	});

	it('keeps hitting the cache when rows and cells were inserted out of order', () => {
		const sheet = createWorksheet('S', 1);
		for (let r = 400; r >= 0; r--)
			for (let c = 4; c >= 0; c--) putCell(sheet, r, c, { value: `t ${(r * 7 + c) % 53} ${c}` });
		const expected = fresh(sheet);
		for (let save = 0; save < 3; save++) {
			const ctx = context();
			const intern = vi.spyOn(ctx.strings, 'id');
			const xml = reusableSheetDataXml(ctx, sheet);
			expect({ xml, strings: ctx.strings.xml() }).toEqual(expected);
			// After the first save only the distinct texts are replayed.
			if (save > 0) expect(intern.mock.calls.length).toBeLessThan(400);
		}
	});

	it('leaves the table untouched when a replay is rejected', () => {
		const sheet = makeSheet();
		reusableSheetDataXml(context(), sheet);
		const ctx = context();
		ctx.strings.id('from an earlier sheet');
		const intern = vi.spyOn(ctx.strings, 'id');
		reusableSheetDataXml(ctx, sheet);
		const expected = fresh(sheet, ['from an earlier sheet']);
		expect(ctx.strings.xml()).toBe(expected.strings);
		// The rejected replay interned nothing before the fresh write.
		expect(intern.mock.calls.length).toBeGreaterThanOrEqual(ROWS * TEXT_COLS);
	});

	it('refuses a replay whose new ids would follow another order than the sheet first uses them', () => {
		const filled = (name: string, texts: string[]): Worksheet => {
			const sheet = createWorksheet(name, 1);
			texts.forEach((value, c) => putCell(sheet, 0, c, { value }));
			for (let r = 1; r <= 2_000; r++) putCell(sheet, r, 0, { value: r + 0.5 });
			return sheet;
		};
		const first = filled('One', ['X', 'Y', 'Z', 'P']);
		const second = filled('Two', ['Q', 'P']);
		const save = (write: (ctx: CellWriteContext, sheet: Worksheet) => string) => {
			const ctx = context();
			const xml = [first, second].map((sheet) => write(ctx, sheet));
			return { xml, strings: ctx.strings.xml() };
		};
		save(reusableSheetDataXml);
		putCell(first, 0, 3, { value: 'Y' });
		const cached = save(reusableSheetDataXml);
		expect(cached).toEqual(save(sheetDataXml));
	});
});
