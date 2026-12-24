// Random edits by the user and by others on one file, taken over in turns: the open workbook saves
// what others stored, undo never removes a text of theirs, and redo comes back to the same cells.
import { describe, expect, it } from 'vitest';
import { getCell } from '../cells';
import { createEditSession } from '../edit';
import { inputText } from '../edit/context';
import type { EditSession } from '../edit/types';
import { calculateOnOpen, loadXlsx, saveXlsx } from '../index';
import type { Workbook } from '../model';
import { createWorkbook } from '../workbook';
import { adoptWorkbook } from './live-adopt';
import { lookOf } from './live-alike';

function random(seed: number) {
	let state = seed;
	return (below: number): number => {
		state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
		return (state >> 8) % below;
	};
}
type Pick = ReturnType<typeof random>;

function edit(session: EditSession, pick: Pick, label: string): void {
	const sheet = pick(session.workbook.sheets.length);
	const [row, col] = [pick(14), pick(5)];
	const range = { start: { row, col }, end: { row: row + pick(3), col: col + pick(2) } };
	switch (pick(12)) {
		case 0:
			return session.insertRows(sheet, row, 1 + pick(2));
		case 1:
			return session.deleteRows(sheet, row, 1);
		case 2:
			return session.insertColumns(sheet, col, 1);
		case 3:
			return session.applyStyle(sheet, [range], { font: { bold: true }, numFmt: '0.0' });
		case 4:
			return session.setRowHeight(sheet, [row], 20 + pick(30));
		case 5:
			return session.setCellInput(sheet, row, col, `=SUM(A1:B${2 + pick(9)})+Two!B2`);
		case 6:
			return session.clearRange(sheet, range, 'contents');
		case 7:
			return session.setColumnWidth(sheet, [col], 10 + pick(20));
		default:
			return session.setCellInput(sheet, row, col, `${label}${pick(100_000)}`);
	}
}

const state = (workbook: Workbook) =>
	workbook.sheets.map((sheet) => ({
		name: sheet.name,
		cells: [...sheet.rows]
			.sort(([a], [b]) => a - b)
			.flatMap(([row, cells]) =>
				[...cells]
					.sort(([a], [b]) => a - b)
					.filter(([, cell]) => cell.value !== null || cell.formula || cell.styleId)
					.map(([col, cell]) => [
						row,
						col,
						cell.formula ? `=${cell.formula}` : null,
						cell.value,
						lookOf(workbook.styles[cell.styleId ?? 0]!),
					]),
			),
		heights: [...sheet.rowInfo]
			.filter(([, { height }]) => height !== undefined)
			.map(([row, { height }]) => [row, height])
			.sort(([a], [b]) => a! - b!),
	}));
const theirs = (workbook: Workbook) =>
	workbook.sheets
		.flatMap(({ rows }) => [...rows.values()].flatMap((cells) => [...cells.values()]))
		.map((cell) => inputText(cell))
		.filter((text) => text.startsWith('T'))
		.sort();

describe('adoptWorkbook with random edits', () => {
	it.each(Array.from({ length: 60 }, (_, seed) => seed + 1))('seed %i', async (seed) => {
		const pick = random(seed * 7919);
		const first = createEditSession(createWorkbook({ sheets: ['One', 'Two'] }));
		for (let row = 0; row < 12; row++)
			for (let col = 0; col < 4; col++)
				if (pick(4))
					first.setCellInput(pick(2), row, col, pick(2) ? `w${row}.${col}` : `${pick(9)}`);
		first.setCellInput(0, 12, 1, '=SUM(B1:B12)');
		const session = createEditSession(await loadXlsx(await saveXlsx(first.workbook)));
		const { workbook } = session;
		let kept = 0;
		for (let round = 0; round < 3; round++) {
			for (let i = pick(4); i >= 0; i--) edit(session, pick, 'M');
			if (pick(3) === 0) session.undo();
			const other = createEditSession(await loadXlsx(await saveXlsx(workbook)));
			for (let i = pick(3); i >= 0; i--) edit(other, pick, 'T');
			const stored = await saveXlsx(other.workbook);
			const next = await loadXlsx(stored);
			calculateOnOpen(next);
			adoptWorkbook(session, next);
			const expected = await loadXlsx(stored);
			calculateOnOpen(expected);
			expect(state(workbook)).toEqual(state(expected));
			expect(state(await loadXlsx(await saveXlsx(workbook)))).toEqual(state(expected));

			const now = state(workbook);
			const texts = theirs(workbook);
			let steps = 0;
			while (session.undo()) {
				steps++;
				expect(theirs(workbook)).toEqual(expect.arrayContaining(texts));
			}
			kept += steps;
			for (let i = 0; i < steps; i++) session.redo();
			expect(state(workbook)).toEqual(now);
		}
		expect(kept).toBeGreaterThanOrEqual(0);
		expect(getCell(workbook.sheets[0]!, 0, 0)).toBe(workbook.sheets[0]!.rows.get(0)?.get(0));
	});
});
