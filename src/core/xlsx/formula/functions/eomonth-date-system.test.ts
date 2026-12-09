import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadXlsx } from '../../read';
import { saveXlsx } from '../../write';
import { book, E, engine, get } from '../test-helpers';

const lastSerial1900 = 2_958_465; // 9999-12-31
const dateSystemDifference = 1462;

it.each([false, true])(
	'EOMONTH validates the start date before shifting months (1904: %s)',
	async (date1904) => {
		const last = lastSerial1900 - (date1904 ? dateSystemDifference : 0);
		const workbook = book({
			A1: last + 0.5,
			A2: last + 1,
			A3: last - 31,
			A4: '=DATE(2024,1,31)',
			A5: '=DATE(2024,2,29)',
			B1: '=EOMONTH(A1,0)',
			B2: '=EOMONTH(A2,-1)',
			B3: '=EOMONTH(A1,1)',
			B4: '=EOMONTH(A3,1.9)',
			B5: '=EOMONTH(A4,1)',
			B6: '=EDATE(A4,1)',
			B7: '=EOMONTH(NA(),1)',
		});
		workbook.date1904 = date1904;
		const verify = (sheet: typeof workbook) => {
			expect(get(sheet, 'B1')).toBe(last);
			// January 1, 10000 is invalid even though shifting one month back lands in 9999.
			expect(get(sheet, 'B2')).toEqual(E.NUM);
			expect(get(sheet, 'B3')).toEqual(E.NUM);
			expect(get(sheet, 'B4')).toBe(last);
			expect(get(sheet, 'B5')).toBe(get(sheet, 'A5'));
			expect(get(sheet, 'B6')).toBe(get(sheet, 'A5'));
			expect(get(sheet, 'B7')).toEqual(E.NA);
		};
		engine(workbook).recalculateAll();
		verify(workbook);

		const bytes = await saveXlsx(workbook);
		const archive = await JSZip.loadAsync(bytes, { checkCRC32: true });
		const xml = await archive.file('xl/worksheets/sheet1.xml')!.async('string');
		expect(xml).toMatch(
			/<c\b(?=[^>]*\br="B2")(?=[^>]*\bt="e")[^>]*>\s*<f>EOMONTH\(A2,-1\)<\/f>\s*<v>#NUM!<\/v><\/c>/s,
		);
		const reopened = await loadXlsx(bytes);
		expect(Boolean(reopened.date1904)).toBe(date1904);
		verify(reopened);
		engine(reopened).recalculateAll();
		verify(reopened);
	},
);
