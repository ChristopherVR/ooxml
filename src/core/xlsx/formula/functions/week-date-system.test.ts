import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadXlsx } from '../../read';
import { saveXlsx } from '../../write';
import { book, E, engine, get } from '../test-helpers';

const lastSerial1900 = 2_958_465; // 9999-12-31
const dateSystemDifference = 1462;

it.each([false, true])(
	'uses the workbook date system for the last valid week day (1904: %s)',
	async (date1904) => {
		const last = lastSerial1900 - (date1904 ? dateSystemDifference : 0);
		const workbook = book({
			A1: last + 0.5,
			A2: last + 1,
			B1: '=WEEKDAY(A1)',
			B2: '=WEEKDAY(A2)',
			C1: '=WEEKNUM(A1)',
			C2: '=WEEKNUM(A2)',
			D1: '=WEEKNUM(A1,21)',
			D2: '=WEEKNUM(A2,21)',
			E1: '=ISOWEEKNUM(A1)',
			E2: '=ISOWEEKNUM(A2)',
		});
		workbook.date1904 = date1904;
		const verify = (sheet: typeof workbook) => {
			// At noon on the last supported date (a Friday), the fractional day stays valid.
			expect(get(sheet, 'B1')).toBe(6);
			expect(get(sheet, 'C1')).toBe(53);
			expect(get(sheet, 'D1')).toBe(52);
			expect(get(sheet, 'E1')).toBe(52);
			for (const col of ['B', 'C', 'D', 'E']) expect(get(sheet, `${col}2`)).toEqual(E.NUM);
		};
		engine(workbook).recalculateAll();
		verify(workbook);

		const bytes = await saveXlsx(workbook);
		const archive = await JSZip.loadAsync(bytes);
		const xml = await archive.file('xl/worksheets/sheet1.xml')!.async('string');
		expect(xml).toMatch(/<c\b(?=[^>]*\br="E2")(?=[^>]*\bt="e")[^>]*>.*?<v>#NUM!<\/v><\/c>/s);
		const reopened = await loadXlsx(bytes);
		expect(Boolean(reopened.date1904)).toBe(date1904);
		verify(reopened);
		engine(reopened).recalculateAll();
		verify(reopened);
	},
);
