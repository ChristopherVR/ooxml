import { describe, expect, it } from 'vitest';

import { createWorkbook } from '../workbook';
import { sheetToCsv } from './csv';

describe('CSV export of blank rows', () => {
	it.each([',', '||', ''])('pads both missing and empty rows with delimiter %j', (delimiter) => {
		const workbook = createWorkbook();
		const sheet = workbook.sheets[0]!;
		sheet.rows.set(2, new Map([[2, { value: 'Dock East' }]]));
		sheet.rows.set(3, new Map());
		sheet.rows.set(5, new Map([[0, { value: 'Ready' }]]));
		const empty = delimiter ? '' : '""';
		const value = (text: string) => (delimiter ? text : `"${text}"`);
		const blank = [empty, empty, empty].join(delimiter);

		expect(sheetToCsv(workbook, 0, { delimiter })).toBe(
			[
				blank,
				blank,
				[empty, empty, value('Dock East')].join(delimiter),
				blank,
				blank,
				[value('Ready'), empty, empty].join(delimiter),
				'',
			].join('\r\n'),
		);
	});

	it('preserves leading and interior blank lines in a single-column sheet', () => {
		const workbook = createWorkbook();
		const sheet = workbook.sheets[0]!;
		sheet.rows.set(1, new Map([[0, { value: 'Pending' }]]));
		sheet.rows.set(3, new Map([[0, { value: 'Ready' }]]));

		expect(sheetToCsv(workbook, 0)).toBe('\r\nPending\r\n\r\nReady\r\n');
	});
});
