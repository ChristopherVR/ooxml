// What an undo leaves of entries that two people wrote at the same moment.
import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { getCell } from '../cells';
import { createEditSession } from '../edit/session';
import type { ConditionalFormat, DataValidation } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { type Peer, peer, sync } from './test-support/peers';

const range = (ref: string) => parseRange(ref)!;
const above = (value: string, ref = 'A1:A9'): ConditionalFormat => ({
	ranges: [range(ref)],
	rules: [{ type: 'cellIs', operator: 'greaterThan', formulas: [value], style: {}, priority: 1 }],
});
const whole = (formula1: string, ref: string): DataValidation => ({
	ranges: [range(ref)],
	type: 'whole',
	operator: 'greaterThan',
	formula1,
});
const sheetOf = (p: Peer) => p.edit.workbook.sheets[0]!;
const rules = (p: Peer): string[] =>
	sheetOf(p)
		.conditionalFormats.flatMap((format) => format.rules)
		.sort((a, b) => a.priority - b.priority)
		.map((rule) => (rule.type === 'cellIs' ? rule.formulas[0]! : rule.type));

/** Two people in a room of a file with three rules; their client ids say whose write wins. */
async function pair(first: number, second: number) {
	const edit = createEditSession(createWorkbook());
	for (const value of ['30', '20', '10']) edit.addConditionalFormat(0, above(value));
	const a = peer(await loadXlsx(await saveXlsx(edit.workbook)), undefined, first);
	return { a, b: peer(createWorkbook(), a, second) };
}

describe.each([
	[1, 2],
	[2, 1],
])('an undo of what two people changed at once (%i, %i)', (first, second) => {
	it('takes back one new rule and leaves every other rule of the sheet', async () => {
		const { a, b } = await pair(first, second);
		a.edit.addConditionalFormat(0, above('1', 'B1:B9'));
		b.edit.addConditionalFormat(0, above('2', 'C1:C9'));
		sync(a, b);
		const all = ['1', '10', '2', '20', '30'];
		for (const [p, own] of [
			[a, '1'],
			[b, '2'],
		] as const) {
			p.room.undo();
			sync(a, b);
			for (const q of [a, b, peer(createWorkbook(), a, 9)]) {
				expect(rules(q).sort()).toEqual(all.filter((value) => value !== own));
				expect(rules(q).filter((value) => value.length > 1)).toEqual(['10', '20', '30']);
			}
			p.room.redo();
			sync(a, b);
			for (const q of [a, b]) expect(rules(q).sort()).toEqual(all);
		}
		expect([...a.errors, ...b.errors]).toEqual([]);
	});

	it.each<[string, (p: Peer, text: string) => void, (p: Peer) => unknown, unknown]>([
		[
			'cell',
			(p, text) => p.edit.setCellInput(0, 0, 3, text),
			(p) => getCell(sheetOf(p), 0, 3)?.value,
			'0',
		],
		[
			'comment',
			(p, text) => p.edit.setComment(0, { row: 0, col: 3 }, text, 'Ann'),
			(p) => sheetOf(p).comments.map(({ text }) => text),
			['0'],
		],
		[
			'frozen panes',
			(p, text) => p.edit.setFreeze(0, { rows: text.length, cols: 0 }),
			(p) => sheetOf(p).view.freeze?.rows,
			1,
		],
		[
			'row height',
			(p, text) => p.edit.setRowHeight(0, [0], 20 + text.length),
			(p) => sheetOf(p).rowInfo.get(0)?.height,
			21,
		],
		['sheet name', (p, text) => p.edit.renameSheet(0, `S${text}`), (p) => sheetOf(p).name, 'S0'],
		[
			'defined name',
			(p, text) => p.edit.setDefinedName({ name: 'Rate', formula: text }),
			(p) => p.edit.workbook.definedNames.find(({ name }) => name === 'Rate')?.formula,
			'0',
		],
	])('puts the older %s back', async (_name, change, read, older) => {
		const { a, b } = await pair(first, second);
		change(a, '0');
		sync(a, b);
		const start = read(a);
		expect(start).toEqual(older);
		change(a, '11');
		change(b, '222');
		sync(a, b);
		expect(read(a)).toEqual(read(b));
		// The one whose value lost has nothing on the screen to take back.
		const winner = first > second ? a : b;
		winner.room.undo();
		sync(a, b);
		for (const p of [a, b, peer(createWorkbook(), b, 9)]) {
			expect(read(p)).toEqual(older);
			expect(p.errors).toEqual([]);
		}
	});

	it('never reaches the edit before the one that is undone', async () => {
		const { a, b } = await pair(first, second);
		a.edit.setCellInput(0, 0, 3, 'before');
		a.edit.addConditionalFormat(0, above('1', 'B1:B9'));
		sync(a, b);
		// Every rule is numbered anew, so the one of the first person is an entry of the second by now.
		b.edit.addConditionalFormat(0, above('2', 'C1:C9'));
		sync(a, b);
		a.room.undo();
		sync(a, b);
		for (const p of [a, b]) {
			expect(getCell(sheetOf(p), 0, 3)?.value).toBe('before');
			expect(rules(p)).toHaveLength(5);
		}
		a.room.undo();
		expect(getCell(sheetOf(a), 0, 3)).toBeUndefined();
		expect(a.room.canUndo()).toBe(false);
	});

	it('leaves a validation that both cut', async () => {
		const { a, b } = await pair(first, second);
		const put = (p: Peer, text: string, ref: string) =>
			p.edit.setDataValidation(0, whole(text, ref), range(ref));
		put(a, '0', 'D1:D9');
		sync(a, b);
		put(a, '1', 'D2:D2');
		put(b, '2', 'D8:D8');
		sync(a, b);
		a.room.undo();
		b.room.undo();
		sync(a, b);
		for (const p of [a, b, peer(createWorkbook(), b, 9)])
			expect(sheetOf(p).dataValidations.map(({ formula1 }) => formula1)).toEqual(['0']);
	});

	it('leaves a format to everybody else who uses it', async () => {
		const { a, b } = await pair(first, second);
		const bold = (p: Peer) =>
			[0, 1].map((col) => {
				const id = getCell(sheetOf(p), 0, col)?.styleId ?? 0;
				return p.edit.workbook.styles[id]!.font.bold === true;
			});
		for (const [p, ref] of [
			[a, 'A1:A1'],
			[b, 'B1:B1'],
		] as const) {
			p.edit.applyStyle(0, [range(ref)], { font: { bold: true } });
			sync(a, b);
		}
		a.room.undo();
		sync(a, b);
		for (const p of [a, b, peer(createWorkbook(), a, 9)]) expect(bold(p)).toEqual([false, true]);
	});
});
