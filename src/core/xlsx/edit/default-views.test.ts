import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { createWorkbook } from '../workbook';
import { createEditSession } from './session';
import type { WorkbookChange } from './types';

function sorted() {
	const edit = createEditSession(createWorkbook({ sheets: ['Sheet1', 'Other'] }));
	edit.setRangeValues(0, { row: 0, col: 0 }, [['N'], [3], [1], [2]]);
	edit.setAutoFilter(0, parseRange('A1:A4')!);
	edit.showNamedSheetView(0, edit.saveNamedSheetView(0, 'Sorted'));
	edit.sort(0, parseRange('A1:A4')!, [{ col: 0 }], true);
	const changes: WorkbookChange[] = [];
	edit.onChange((change) => changes.push(change));
	const sheet = edit.workbook.sheets[0]!;
	const shown = () => [1, 2, 3].map((row) => sheet.rows.get(row)?.get(0)?.value);
	return { edit, sheet, changes, shown };
}

describe('external changes under a sheet view', () => {
	it('keeps the order when nothing changed', () => {
		const { edit, changes, shown } = sorted();
		edit.setRangeValues(0, { row: 1, col: 0 }, [[9]]);
		changes.length = 0;
		expect(edit.applyExternal(() => undefined)).toBe(false);
		expect(shown()).toEqual([9, 2, 3]);
		expect(changes).toEqual([]);
	});

	it('reports the rows a change that failed part way moved', () => {
		const { edit, sheet, changes, shown } = sorted();
		expect(() =>
			edit.applyExternal(() => {
				sheet.rows.get(1)!.get(0)!.value = 0;
				throw new Error('stopped');
			}),
		).toThrow('stopped');
		expect(shown()).toEqual([0, 1, 2]);
		expect(changes).toMatchObject([{ kind: 'remote', structural: true, external: true }]);
	});

	it('assumes any sheet when a host does not say which it changed', () => {
		const { edit, changes } = sorted();
		const cell = { sheet: 1, row: 0, col: 0 };
		edit.applyExternal(() => ({ label: 'x', cells: [cell] }));
		edit.applyExternal(() => ({ label: 'x', cells: [cell], sheets: [1] }));
		expect(changes.map(({ structural }) => structural)).toEqual([true, false]);
	});
});
