import { expect, it } from 'vitest';
import { parseRange } from '../address';
import { createWorkbook } from '../workbook';
import { createEditSession } from './session';
import type { WorkbookChange } from './types';

function setup() {
	const book = createWorkbook({ sheets: ['North', 'South'] });
	const session = createEditSession(book, { recalc: false });
	const changes: WorkbookChange[] = [];
	session.onChange((change) => changes.push(change));
	return { session, changes };
}
function range(address: string) {
	const r = parseRange(address);
	if (!r) throw new Error(address);
	return r;
}

it('reports a Ctrl+Enter rectangle larger than 256 individual areas only after commit', () => {
	const { session, changes } = setup();
	session.batch('Typing', () => {
		for (let row = 0; row < 40; row++)
			for (let col = 0; col < 10; col++) session.setCellInput(0, row, col, 'written');
		expect(changes).toEqual([]);
	});
	expect(changes).toHaveLength(1);
	expect(changes[0]?.batchCells).toEqual([{ sheet: 0, ranges: [range('A1:J40')] }]);
	expect(changes[0]?.ranges).toHaveLength(400);
	session.undo();
	session.redo();
	expect(changes.slice(1).map((c) => c.batchCells)).toEqual([undefined, undefined]);
});

it('preserves gaps, first-touch sheet order and one target per sheet across nested edits', () => {
	const { session, changes } = setup();
	session.batch('Mixed', () => {
		session.clearRange(0, range('F4:G5'), 'formats');
		session.clearRange(1, range('A1:A2'), 'contents');
		session.batch('More', () => {
			session.setCellValue(0, 3, 4, 42);
			session.setCellValue(0, 3, 4, 44);
			session.clearRange(1, range('D4:E5'), 'all');
			session.clearRange(1, range('D4'), 'contents');
		});
		session.clearRange(0, range('C1'), 'comments');
	});
	expect(changes.map((c) => c.batchCells)).toEqual([
		[
			{ sheet: 1, ranges: [range('A1:A2'), range('D4:E5')] },
			{ sheet: 0, ranges: [range('E4')] },
		],
	]);
});

it('omits aborted edits and never replays stale ranges in a later batch', () => {
	const { session, changes } = setup();
	expect(() =>
		session.batch('Invalid', () => {
			session.setCellInput(0, 0, 0, 'x');
			throw new Error('rollback');
		}),
	).toThrow('rollback');
	expect(changes).toEqual([]);
	session.batch('Format only', () => session.clearRange(0, range('A1'), 'formats'));
	session.batch('Shift', () => {
		session.setCellValue(0, 0, 0, 7);
		session.insertRows(0, 0, 1);
	});
	session.batch('Fresh', () => session.setCellValue(1, 4, 5, 9));
	expect(changes.map((c) => c.batchCells)).toEqual([
		undefined,
		undefined,
		[{ sheet: 1, ranges: [range('F5')] }],
	]);
});
