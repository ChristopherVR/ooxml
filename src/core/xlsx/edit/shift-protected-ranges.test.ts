// Worksheet range elements follow row and column edits. `protectedRanges`
// (Allow Edit Ranges), `cellWatches` and `smartTags` are kept as XML and `ignoredErrors` is modelled;
// none of them moved with their cells, so a saved file named the wrong cells.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { loadXlsx } from '../read/index';
import { miniPackage, ws } from '../write/mini-package-fixtures';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';

// The schema puts these four after `sheetData`, in this order (`WORKSHEET_CHILD_ORDER`). B5 holds the value an edit range
// unlocks without the sheet password.
const TAIL =
	'<protectedRanges>' +
	'<protectedRange name="Inputs" sqref="B5" securityDescriptor="O:SYG:SYD:(A;;CC;;;WD)"/>' +
	'<protectedRange name="Many" sqref="D2:D4 F:G"/>' +
	'</protectedRanges>' +
	'<cellWatches><cellWatch r="B5"/><cellWatch r="C9"/></cellWatches>' +
	'<ignoredErrors><ignoredError sqref="B5:B6" formula="1"/></ignoredErrors>' +
	'<smartTags><cellSmartTags r="B5"><cellSmartTag type="0"/></cellSmartTags></smartTags>';

const ROWS = '<row r="5"><c r="B5"><v>5</v></c></row>';

async function open(tail = TAIL) {
	const wb = await loadXlsx(
		await miniPackage({ sheets: [{ name: 'Sheet1', xml: ws(ROWS, '', tail) }] }),
	);
	return { wb, s: createEditSession(wb, { recalc: false }) };
}

/** The sheet XML a download would carry. */
async function saved(wb: Awaited<ReturnType<typeof open>>['wb']): Promise<string> {
	const zip = await JSZip.loadAsync(await saveXlsx(wb));
	return zip.file('xl/worksheets/sheet1.xml')!.async('string');
}

describe('range elements of a worksheet follow row and column edits', () => {
	it('moves the edit range, the watch, the ignored error and the smart tag with an inserted row', async () => {
		const { wb, s } = await open();
		s.insertRows(0, 0, 2);
		const xml = await saved(wb);
		expect(xml).toContain('<protectedRange name="Inputs" sqref="B7"');
		expect(xml).toContain('securityDescriptor="O:SYG:SYD:(A;;CC;;;WD)"');
		expect(xml).toContain('name="Many" sqref="D4:D6');
		expect(xml).toContain('<cellWatch r="B7"/>');
		expect(xml).toContain('<cellWatch r="C11"/>');
		expect(xml).toContain('<ignoredError sqref="B7:B8" formula="1"/>');
		expect(xml).toContain('<cellSmartTags r="B7">');
		expect(xml).not.toContain('sqref="B5"');
	});

	it('leaves a token as written when the edit does not move it, whole columns included', async () => {
		const { wb, s } = await open();
		s.insertRows(0, 2, 1);
		const xml = await saved(wb);
		expect(xml).toContain('<protectedRange name="Many" sqref="D2:D5 F:G"/>');
		expect(xml).toContain('<protectedRange name="Inputs" sqref="B6"');
	});

	it('moves ranges with inserted and deleted columns', async () => {
		const { wb, s } = await open();
		s.insertColumns(0, 0, 1);
		let xml = await saved(wb);
		expect(xml).toContain('<protectedRange name="Inputs" sqref="C5"');
		expect(xml).toContain('<cellWatch r="C5"/>');
		expect(xml).toContain('<ignoredError sqref="C5:C6" formula="1"/>');
		s.deleteColumns(0, 0, 1);
		xml = await saved(wb);
		expect(xml).toContain('<protectedRange name="Inputs" sqref="B5"');
	});

	it('removes what its deleted cells carried and trims what they only partly covered', async () => {
		const { wb, s } = await open();
		s.deleteRows(0, 4, 1);
		const xml = await saved(wb);
		// The edit range, the watch and the smart tag sat on the deleted row: they go, with
		// their containers once empty. The watch and the ignored error that reach past it stay.
		expect(xml).not.toContain('name="Inputs"');
		expect(xml).toContain('<protectedRange name="Many" sqref="D2:D4 F:G"/>');
		expect(xml).not.toContain('<cellWatch r="B');
		expect(xml).toContain('<cellWatch r="C8"/>');
		expect(xml).toContain('<ignoredError sqref="B5" formula="1"/>');
		expect(xml).not.toContain('smartTags');
	});

	it('drops the whole element when every cell it covered is deleted', async () => {
		const { wb, s } = await open(
			'<protectedRanges><protectedRange name="Only" sqref="B5"/></protectedRanges>' +
				'<ignoredErrors><ignoredError sqref="B5" formula="1"/></ignoredErrors>',
		);
		s.deleteRows(0, 4, 1);
		const xml = await saved(wb);
		expect(xml).not.toContain('protectedRanges');
		expect(xml).not.toContain('ignoredErrors');
		expect(wb.sheets[0]!.ignoredErrors).toBeUndefined();
	});

	it('moves only the cells of an insert-cells band and leaves the rest', async () => {
		const { wb, s } = await open();
		// Column B of rows 1 and below moves down one row; D and F:G are outside the band.
		s.insertCellsShift(0, parseRange('A1:B1')!, 'down');
		const xml = await saved(wb);
		expect(xml).toContain('<protectedRange name="Inputs" sqref="B6"');
		expect(xml).toContain('<protectedRange name="Many" sqref="D2:D4 F:G"/>');
		expect(xml).toContain('<ignoredError sqref="B6:B7" formula="1"/>');
	});

	it('drops an edit range an insert pushes off the grid, as every shifted range is', async () => {
		const { wb, s } = await open(
			'<protectedRanges><protectedRange name="Edge" sqref="B1048576"/></protectedRanges>',
		);
		s.insertRows(0, 1, 1);
		expect(await saved(wb)).not.toContain('protectedRange');
	});

	it('keeps a reference it cannot read as written and moves the others', async () => {
		const { wb, s } = await open(
			'<protectedRanges><protectedRange name="Odd" sqref="B5 D2:D4 NOT-A-REF"/></protectedRanges>' +
				'<cellWatches><cellWatch r="NOT-A-REF"/></cellWatches>',
		);
		s.deleteRows(0, 4, 1);
		const xml = await saved(wb);
		expect(xml).toContain('<protectedRange name="Odd" sqref="D2:D4 NOT-A-REF"/>');
		expect(xml).toContain('<cellWatch r="NOT-A-REF"/>');
	});

	it('undoes and redoes the move, and brings back what a delete removed', async () => {
		const { wb, s } = await open();
		const before = await saved(wb);
		s.insertRows(0, 0, 2);
		s.undo();
		expect(await saved(wb)).toBe(before);
		s.redo();
		expect(await saved(wb)).toContain('<protectedRange name="Inputs" sqref="B7"');
		s.undo();
		s.deleteRows(0, 4, 1);
		expect(await saved(wb)).not.toContain('name="Inputs"');
		s.undo();
		expect(await saved(wb)).toBe(before);
		expect(wb.sheets[0]!.ignoredErrors).toHaveLength(1);
	});

	it('survives a reload of the saved file', async () => {
		const { wb, s } = await open();
		s.insertRows(0, 0, 2);
		const again = await loadXlsx(await saveXlsx(wb));
		const xml = await saved(again);
		expect(xml).toContain('<protectedRange name="Inputs" sqref="B7"');
		expect(again.sheets[0]!.ignoredErrors?.[0]?.ranges[0]?.start.row).toBe(6);
	});

	it('splits Allow Edit Ranges in Excel 16.0 stored piece order on vertical and horizontal band shifts', async () => {
		// Vertical insert down B2:C3 and delete up B11:C12 (measured in Excel 16.0.20625).
		const { wb: wbV, s: sV } = await open(
			'<protectedRanges>' +
				'<protectedRange name="RangeA" sqref="A1:E5"/>' +
				'<protectedRange name="RangeB" sqref="B2:D4"/>' +
				'<protectedRange name="LeftIn" sqref="A2:C4"/>' +
				'<protectedRange name="RangeC" sqref="A10:E14"/>' +
				'</protectedRanges>',
		);
		sV.insertCellsShift(0, parseRange('B2:C3')!, 'down');
		const xmlV1 = await saved(wbV);
		expect(xmlV1).toContain('<protectedRange name="RangeA" sqref="A1:A5 D1:E5 B1:C7"/>');
		expect(xmlV1).toContain('<protectedRange name="RangeB" sqref="B4:C6 D2:D4"/>');
		expect(xmlV1).toContain('<protectedRange name="LeftIn" sqref="B4:C6 A2:A4"/>');
		sV.deleteCellsShift(0, parseRange('B13:C14')!, 'up');
		// After shifting B2:C3 down 2 rows, RangeC's B:C band shifted down 2 rows first; test clean delete:
		const { wb: wbD, s: sD } = await open(
			'<protectedRanges><protectedRange name="RangeC" sqref="A10:E14"/></protectedRanges>',
		);
		sD.deleteCellsShift(0, parseRange('B11:C12')!, 'up');
		expect(await saved(wbD)).toContain(
			'<protectedRange name="RangeC" sqref="A10:A14 D10:E14 B10:C12"/>',
		);

		// Horizontal insert right B10:C11 (measured in Excel 16.0.20625).
		const { wb: wbH, s: sH } = await open(
			'<protectedRanges>' +
				'<protectedRange name="FullH" sqref="A9:E12"/>' +
				'<protectedRange name="InBotH" sqref="A10:E12"/>' +
				'<protectedRange name="TopInH" sqref="A9:E11"/>' +
				'</protectedRanges>',
		);
		sH.insertCellsShift(0, parseRange('B10:C11')!, 'right');
		const xmlH = await saved(wbH);
		expect(xmlH).toContain('<protectedRange name="FullH" sqref="A9:A12 B9:E9 B12:E12 B10:G11"/>');
		expect(xmlH).toContain('<protectedRange name="InBotH" sqref="A10:A12 B12:E12 B10:G11"/>');
		expect(xmlH).toContain('<protectedRange name="TopInH" sqref="A9:A11 B9:E9 B10:G11"/>');
	});
});
