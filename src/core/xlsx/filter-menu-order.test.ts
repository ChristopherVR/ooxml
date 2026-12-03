import { describe, expect, it } from 'vitest';
import { parseRange } from './address';
import { createEditSession } from './edit/session';
import { filterMenuModel } from './filter-menu';
import { createWorkbook } from './workbook';

describe('filter menu value order', () => {
	it('lists text in the order Excel sorts it', () => {
		const workbook = createWorkbook();
		const session = createEditSession(workbook, { autoRowHeight: false });
		// Excel orders an acute accent before a grave one, hyphens after the same letters without,
		// and symbols before digits before letters (docs/xlsx-parity-status.md, text order).
		const texts = ['b', 'co-op', 'è', 'coop', 'é', '10', '2', 'a', '#', 'A1', 'e'];
		session.setRangeValues(0, { row: 0, col: 0 }, [['Kind'], ...texts.map((t) => [t])]);
		session.setAutoFilter(0, parseRange(`A1:A${texts.length + 1}`)!);
		const sheet = workbook.sheets[0]!;
		const model = filterMenuModel(workbook, sheet, sheet.autoFilter!, 0);
		expect(model.values.map((v) => v.text.normalize('NFC'))).toEqual(
			['#', '10', '2', 'a', 'A1', 'b', 'coop', 'co-op', 'e', 'é', 'è'].map((t) =>
				t.normalize('NFC'),
			),
		);
	});
});
