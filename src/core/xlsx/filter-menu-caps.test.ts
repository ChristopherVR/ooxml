// The value checklist of an AutoFilter drop-down must cover the whole filter
// range, so the criteria it builds hide exactly the rows whose values the user unticked.
import { describe, expect, it } from 'vitest';
import { parseRange } from './address';
import { createEditSession } from './edit/session';
import { checklistCriteria, filterMenuModel } from './filter-menu';
import { createWorkbook } from './workbook';

/** Past a scan window of 100,000 rows, which the checklist once had. */
const WINDOW = 100_000;
const TAIL = 500;

function setup(valueAt: (row: number) => string | null, rows: number) {
	const workbook = createWorkbook();
	const session = createEditSession(workbook, { autoRowHeight: false });
	const data: (string | null)[][] = [['Kind']];
	for (let row = 1; row <= rows; row++) data.push([valueAt(row)]);
	session.setRangeValues(0, { row: 0, col: 0 }, data);
	session.setAutoFilter(0, parseRange(`A1:A${rows + 1}`)!);
	const sheet = workbook.sheets[0]!;
	const hidden = (row: number) => !!sheet.rowInfo.get(row)?.hidden;
	return { workbook, session, sheet, hidden };
}

describe('AutoFilter checklist past the scan window', () => {
	it('keeps rows whose value occurs only below row 100,001 when another value is unticked', () => {
		const { workbook, session, sheet, hidden } = setup(
			(row) => (row > WINDOW ? 'tail' : row % 2 === 0 ? 'a' : 'b'),
			WINDOW + TAIL,
		);
		const model = filterMenuModel(workbook, sheet, sheet.autoFilter!, 0);
		// The user unticks "b" and presses OK: everything the list shows stays ticked.
		const checked = new Set(model.values.map((v) => v.text));
		checked.delete('b');
		session.setFilterCriteria(0, 0, checklistCriteria(model, checked, true));
		expect(hidden(1)).toBe(true); // a "b" row
		expect(hidden(2)).toBe(false); // an "a" row
		expect(hidden(WINDOW + 1)).toBe(false); // the first "tail" row
		expect(hidden(WINDOW + TAIL)).toBe(false); // the last "tail" row
	});

	it('lists every distinct value of the range, however far down', () => {
		const { workbook, sheet } = setup((row) => (row > WINDOW ? 'tail' : 'a'), WINDOW + TAIL);
		const model = filterMenuModel(workbook, sheet, sheet.autoFilter!, 0);
		expect(model.values.map((v) => v.text)).toEqual(['a', 'tail']);
	});

	it('keeps blank rows that occur only below row 100,001 when another value is unticked', () => {
		const { workbook, session, sheet, hidden } = setup(
			(row) => (row > WINDOW ? null : row % 2 === 0 ? 'a' : 'b'),
			WINDOW + TAIL,
		);
		const model = filterMenuModel(workbook, sheet, sheet.autoFilter!, 0);
		expect(model.blanks).toEqual({ checked: true });
		const checked = new Set(model.values.map((v) => v.text));
		checked.delete('b');
		session.setFilterCriteria(0, 0, checklistCriteria(model, checked, true));
		expect(hidden(1)).toBe(true);
		expect(hidden(WINDOW + 1)).toBe(false);
	});
});
