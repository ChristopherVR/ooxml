import { describe, expect, it } from 'vitest';
import { MAX_ROW, parseRange } from '../../address';
import { getCell, putCell } from '../../cells';
import { childMap, sharedWorkbook, sheetPart } from '../../collab/schema';
import { peer, sync } from '../../collab/test-support/peers';
import { createEditSession } from '../../edit/session';
import type { EditSession } from '../../edit/types';
import { cellView } from '../../layout/cell-view';
import type { RichTextRun, Workbook } from '../../model';
import { loadXlsx } from '../../read/index';
import { internStyle, styleAt } from '../../styles';
import { createWorkbook } from '../../workbook';
import { saveXlsx } from '../../write/index';
import type { EditorContext } from '../context';
import { fontCommands } from './font';

function command(session: EditSession, selection: string[], id: string, arg?: unknown) {
	const ranges = selection.map((ref) => parseRange(ref)!);
	const ctx = {
		session: () => session,
		activeSheet: () => 0,
		selection: { get: () => ({ active: ranges[0]!.start, ranges }) },
	} as unknown as EditorContext;
	return fontCommands()
		.find((command) => command.id === 'home.' + id)!
		.run(ctx, arg);
}

// Excel 16 saves the italic A with no run properties. B has a complete font of its own.
function sample() {
	const book = createWorkbook();
	const sheet = book.sheets[0]!;
	const styleId = internStyle(book, { ...styleAt(book, 0), font: { italic: true, size: 11 } });
	const richText: RichTextRun[] = [
		{ text: 'A' },
		{ text: 'B', font: { name: 'Calibri', scheme: 'minor', size: 14, color: { theme: 1 } } },
	];
	putCell(sheet, 0, 0, { value: 'AB', styleId, richText });
	putCell(sheet, 0, 1, { value: 'plain' });
	putCell(sheet, 0, 2, { value: 'AB', styleId, richText });
	return book;
}

const fonts = (book: Workbook, col = 0) =>
	cellView(book, 0, 0, col).rich!.map(({ font }) => [font.bold, font.italic, font.sizePx]);
const original = [
	[false, true, 11 * (96 / 72)],
	[false, false, 14 * (96 / 72)],
];
const bold = [
	[true, true, 11 * (96 / 72)],
	[true, false, 14 * (96 / 72)],
];

describe('Home font commands on rich text', () => {
	it('matches Excel after bold and size, with one undo per command and no change to a shared string elsewhere', async () => {
		const book = sample();
		const edit = createEditSession(book);
		expect(fonts(book)).toEqual(original);
		await command(edit, ['A1:B1'], 'bold');
		expect(fonts(book)).toEqual(bold);
		expect(fonts(book, 2)).toEqual(original);
		const plain = () => getCell(book.sheets[0]!, 0, 1)!;
		expect(styleAt(book, plain().styleId).font.bold).toBe(true);
		expect(plain().richText).toBeUndefined();
		await command(edit, ['A1'], 'font-size', 18);
		const resized = [
			[true, true, 24],
			[true, false, 24],
		];
		expect(fonts(book)).toEqual(resized);
		expect(fonts(await loadXlsx(await saveXlsx(book)))).toEqual(resized);
		edit.undo();
		expect(fonts(book)).toEqual(bold);
		edit.undo();
		expect(fonts(book)).toEqual(original);
		expect(plain()).toEqual({ value: 'plain' });
		expect(edit.canUndo()).toBe(false);
		edit.redo();
		expect(fonts(book)).toEqual(bold);
		await command(edit, ['A1'], 'bold');
		expect(fonts(book)).toEqual(original);
	});

	it('changes the family and theme color across selections without freezing an inherited font', async () => {
		const book = sample();
		const edit = createEditSession(book);
		const ranges = ['A1', 'C1'];
		const color = { theme: 4, tint: 0.4 };
		await command(edit, ranges, 'font-name', 'Arial');
		await command(edit, ranges, 'font-color', color);
		for (const result of [book, await loadXlsx(await saveXlsx(book))]) {
			for (const col of [0, 2]) {
				const cell = getCell(result.sheets[0]!, 0, col)!;
				expect(styleAt(result, cell.styleId).font).toMatchObject({
					name: 'Arial',
					color,
					italic: true,
				});
				expect(cell.richText).toEqual([
					{ text: 'A' },
					{ text: 'B', font: { name: 'Arial', size: 14, color } },
				]);
			}
			expect(getCell(result.sheets[0]!, 0, 1)?.richText).toBeUndefined();
		}
	});

	it('keeps an independently plain run when toggling off its last property', async () => {
		const book = createWorkbook();
		book.styles[0]!.font.size = 12;
		const styleId = internStyle(book, {
			...styleAt(book, 0),
			font: { bold: true, italic: true, size: 11 },
		});
		putCell(book.sheets[0]!, 0, 0, {
			value: 'AB',
			styleId,
			richText: [{ text: 'A' }, { text: 'B', font: { bold: true } }],
		});
		await command(createEditSession(book), ['A1'], 'bold');
		for (const result of [book, await loadXlsx(await saveXlsx(book))]) {
			expect(fonts(result)).toEqual([
				[false, true, 11 * (96 / 72)],
				[false, false, 16],
			]);
		}
	});

	it('keeps copied cell formats separate and applies a command even if the cell already has its target size', async () => {
		const book = sample();
		const edit = createEditSession(book);
		const cell = getCell(book.sheets[0]!, 0, 0)!;
		edit.applyStyle(0, [parseRange('A1')!], { font: { size: 18 } });
		expect(cell.richText?.[1]?.font?.size).toBe(14);
		await command(edit, ['A1'], 'font-size', 18);
		expect(cell.richText?.[1]?.font?.size).toBe(18);
		await command(edit, ['A1'], 'grow-font');
		await command(edit, ['A1'], 'italic');
		await command(edit, ['A1'], 'strikethrough');
		await command(edit, ['A1'], 'underline');
		const reopened = await loadXlsx(await saveXlsx(book));
		for (const run of cellView(reopened, 0, 0, 0).rich!) {
			expect(run.font).toMatchObject({
				sizePx: 20 * (96 / 72),
				italic: false,
				strike: true,
				underline: 'single',
			});
		}
	});

	it('updates only stored rich strings in a whole column and leaves unrelated commands alone', async () => {
		const book = sample();
		const sheet = book.sheets[0]!;
		const source = getCell(sheet, 0, 0)!;
		putCell(sheet, MAX_ROW, 0, { ...source });
		const edit = createEditSession(book, { autoRowHeight: false });
		const runs = source.richText;
		await command(edit, ['A1'], 'fill-color', { theme: 5 });
		expect(source.richText).toBe(runs);
		await command(edit, ['A:A'], 'underline-double');
		expect(sheet.rows.size).toBe(2);
		expect(getCell(sheet, MAX_ROW, 0)?.richText?.[1]?.font?.underline).toBe('double');
		expect(getCell(sheet, 0, 2)?.richText?.[1]?.font?.underline).toBeUndefined();
		edit.undo();
		expect(getCell(sheet, MAX_ROW, 0)?.richText).toEqual(runs);
		expect(sheet.columns).toEqual([]);
	});

	it('publishes each changed cell once and undoes style and runs together on both peers', async () => {
		const a = peer(sample(), undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		const sheet = childMap(sharedWorkbook(a.doc).sheets, a.room.sheetKey(0)!)!;
		const cells = sheetPart(sheet, 'cells');
		const writes: string[][] = [];
		cells.observe((event) => writes.push([...event.keysChanged].sort()));
		await command(a.edit, ['A1:B1'], 'bold');
		sync(a, b);
		expect(writes).toEqual([['A1', 'B1']]);
		expect(cells.get('B1')).not.toHaveProperty('r');
		for (const p of [a, b]) expect(fonts(p.edit.workbook)).toEqual(bold);
		a.room.undo();
		sync(a, b);
		expect(a.room.canUndo()).toBe(false);
		for (const p of [a, b]) expect(fonts(p.edit.workbook)).toEqual(original);
		a.room.redo();
		sync(a, b);
		for (const p of [a, b]) expect(fonts(p.edit.workbook)).toEqual(bold);
		// Both cell styles are already 11 pt. Only the explicit B run in A1 changes.
		writes.length = 0;
		await command(a.edit, ['A1:B1'], 'font-size', 11);
		sync(a, b);
		expect(writes).toEqual([['A1']]);
		expect(getCell(b.edit.workbook.sheets[0]!, 0, 0)?.richText?.[1]?.font?.size).toBe(11);
		a.room.undo();
		sync(a, b);
		for (const p of [a, b]) {
			expect(fonts(p.edit.workbook)).toEqual(bold);
			expect(p.errors).toEqual([]);
			expect(p.leftOut).toEqual([]);
			p.room.dispose();
		}
	});
});
