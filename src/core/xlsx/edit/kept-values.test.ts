import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { createWorkbook } from '../workbook';
import { createEditSession } from './session';
import type { EditSession, WorkbookChange } from './types';

const R = (ref: string) => parseRange(ref)!;

function changesOf(...edits: ((session: EditSession) => unknown)[]) {
	const session = createEditSession(createWorkbook());
	session.setRangeValues(0, { row: 0, col: 0 }, [[1], [2], [3]]);
	session.setCellInput(0, 0, 1, '=A1*2');
	const changes: WorkbookChange[] = [];
	session.onChange((change) => changes.push(change));
	for (const edit of edits) edit(session);
	return changes.map(({ valuesKept }) => !!valuesKept);
}

describe('WorkbookChange.valuesKept', () => {
	it('tells formats, sizes and notes, their undo and redo', () => {
		const kept = changesOf(
			(s) => s.applyStyle(0, [R('A1')], { font: { bold: true } }),
			(s) => s.undo(),
			(s) => s.redo(),
			(s) => s.applyStyle(0, [R('F1:F9')], { numFmt: '0.00' }),
			(s) => s.clearRange(0, R('A1:F9'), 'formats'),
			(s) => s.setColumnWidth(0, [0], 20),
			(s) => s.setRowHeight(0, [0], 30),
			(s) => s.setHidden(0, 'col', [0], true),
			(s) => s.merge(0, R('F1:F2'), 'merge'),
		);
		expect(kept).toEqual(Array(9).fill(true));
	});

	it('does not claim it for values, moved cells, hidden rows and filters', () => {
		const kept = changesOf(
			(s) => s.setCellValue(0, 0, 0, 1),
			(s) => s.undo(),
			(s) => s.clearRange(0, R('A1'), 'contents'),
			// Merging keeps the first value only.
			(s) => s.merge(0, R('A2:A3'), 'merge'),
			(s) => s.insertRows(0, 5, 1),
			(s) => s.setHidden(0, 'row', [7], true),
			(s) => s.setAutoFilter(0, R('A1:B3')),
			(s) => s.addSheet(),
		);
		expect(kept).toEqual(Array(8).fill(false));
	});

	it('follows every command of a batch', () => {
		const bold = (s: EditSession) => s.applyStyle(0, [R('A1')], { font: { bold: true } });
		expect(
			changesOf(
				(s) => s.batch('formats', () => (bold(s), s.setColumnWidth(0, [2], 9))),
				(s) => s.batch('mixed', () => (s.setCellValue(0, 0, 0, 5), bold(s))),
			),
		).toEqual([true, false]);
	});
});
