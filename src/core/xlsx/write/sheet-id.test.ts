// A deleted sheet's id is never handed to a sheet added later, so a part the save copies as it
// was is never re-pointed at an unrelated sheet, and editing on writes what saving, loading and
// editing on does.
import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/index';
import { saveXlsx } from './index';
import { chartsheetPackage, formulas, text } from './test-support/chartsheet-package';

describe('a deleted sheet id is never reused', () => {
	const sheets = [
		{ name: 'Chart1', sheetId: 1 },
		{ name: 'Other', sheetId: 2 },
		{ name: 'Data', sheetId: 3 },
	];

	async function deletedThenAdded() {
		const wb = await loadXlsx(await chartsheetPackage(sheets));
		const s = createEditSession(wb, { recalc: false });
		s.deleteSheet(2);
		s.addSheet('Budget');
		return wb;
	}

	it('does not give the new sheet the deleted sheet id', async () => {
		const wb = await deletedThenAdded();
		expect(wb.sheets.map((sheet) => sheet.sheetId)).toEqual([1, 2, 4]);
	});

	it('keeps the deleted sheet reference as #REF! whatever sheet is added later', async () => {
		const wb = await deletedThenAdded();
		const saved = await saveXlsx(wb);
		expect(formulas(await text(saved, 'xl/charts/chart1.xml'))).toEqual([
			'#REF!',
			'#REF!',
			'#REF!',
		]);
	});

	it('writes the same copied chart whether or not the workbook was saved and loaded between the edits', async () => {
		const direct = await deletedThenAdded();
		// The same edits with a save and load between the delete and the add.
		const between = await loadXlsx(await chartsheetPackage(sheets));
		createEditSession(between, { recalc: false }).deleteSheet(2);
		const reloaded = await loadXlsx(await saveXlsx(between));
		createEditSession(reloaded, { recalc: false }).addSheet('Budget');
		expect(formulas(await text(await saveXlsx(reloaded), 'xl/charts/chart1.xml'))).toEqual([
			'#REF!',
			'#REF!',
			'#REF!',
		]);
		expect(await text(await saveXlsx(direct), 'xl/charts/chart1.xml')).toBe(
			await text(await saveXlsx(reloaded), 'xl/charts/chart1.xml'),
		);
	});

	it('keeps the mark through undo of the delete and a later delete', async () => {
		const wb = await loadXlsx(await chartsheetPackage(sheets));
		const s = createEditSession(wb, { recalc: false });
		s.deleteSheet(2);
		s.undo();
		expect(wb.sheets.map((sheet) => sheet.sheetId)).toEqual([1, 2, 3]);
		s.deleteSheet(2);
		s.addSheet('First');
		s.deleteSheet(2);
		s.addSheet('Second');
		const ids = wb.sheets.map((sheet) => sheet.sheetId);
		expect(new Set(ids).size).toBe(ids.length);
		expect(Math.min(...ids.slice(2))).toBeGreaterThan(3);
	});
});
