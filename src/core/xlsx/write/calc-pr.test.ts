import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { getCell, putCell } from '../cells';
import { cellInputText } from '../edit/input-text';
import { createEditSession } from '../edit/session';
import { cellError } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from './index';
import { HEAD, R, X, miniPackage, ws } from './mini-package-fixtures';

/** A package whose formula has a cached result and whose calcPr carries source attributes. */
const SOURCE_CALC_PR = '<calcPr calcId="124519" concurrentCalc="0"/>';
const bytes = () =>
	miniPackage({
		sheets: [
			{
				name: 'Sheet1',
				xml: ws('<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*10</f><v>20</v></c></row>'),
			},
		],
		parts: {
			'xl/workbook.xml': `${HEAD}<workbook xmlns="${X}" xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>${SOURCE_CALC_PR}</workbook>`,
		},
	});

/** The attributes of the saved `calcPr` element. */
async function savedCalcPr(saved: Uint8Array): Promise<Record<string, string>> {
	const xml = await JSZip.loadAsync(saved).then((zip) =>
		zip.file('xl/workbook.xml')!.async('string'),
	);
	const tag = /<calcPr\b([^>]*)\/>/.exec(xml)?.[1] ?? '';
	return Object.fromEntries([...tag.matchAll(/(\w+)="([^"]*)"/g)].map((m) => [m[1]!, m[2]!]));
}

describe('calcPr on save', () => {
	it('keeps the loaded calcPr when nothing was edited', async () => {
		const saved = await saveXlsx(await loadXlsx(await bytes()));
		expect(await savedCalcPr(saved)).toEqual({ calcId: '124519', concurrentCalc: '0' });
	});

	it('round-trips R1C1 display settings while keeping A1 formulas and calculation results', async () => {
		const workbook = await loadXlsx(await bytes());
		const session = createEditSession(workbook);
		const loaded = async () => loadXlsx(await saveXlsx(workbook));

		session.setReferenceStyle('R1C1');
		const r1c1 = await loaded();
		expect(r1c1.refMode).toBe('R1C1');
		expect(cellInputText(r1c1, 0, 0, 1)).toBe('=RC[-1]*10');
		expect(getCell(r1c1.sheets[0]!, 0, 1)).toMatchObject({ formula: 'A1*10', value: 20 });

		session.undo();
		expect(workbook.refMode).toBeUndefined();
		expect(cellInputText(workbook, 0, 0, 1)).toBe('=A1*10');
		session.redo();
		expect(workbook.refMode).toBe('R1C1');

		const edit = createEditSession(r1c1);
		edit.setReferenceStyle('A1');
		const saved = await saveXlsx(r1c1);
		expect(await savedCalcPr(saved)).toMatchObject({ refMode: 'A1', concurrentCalc: '0' });
		expect(cellInputText(await loadXlsx(saved), 0, 0, 1)).toBe('=A1*10');
	});

	it('sets fullCalcOnLoad when an edited formula was not recalculated', async () => {
		const wb = await loadXlsx(await bytes());
		createEditSession(wb, { recalc: false }).setCellInput(0, 0, 1, '=A1*3');
		expect(wb.valuesStale).toBe(true);
		const attrs = await savedCalcPr(await saveXlsx(wb));
		expect(attrs).toEqual({ calcId: '124519', concurrentCalc: '0', fullCalcOnLoad: '1' });
	});

	it('sets fullCalcOnLoad for a formula written without a cached result', async () => {
		const wb = createWorkbook({ sheets: ['Sheet1'] });
		putCell(wb.sheets[0]!, 0, 0, { value: null, formula: 'NOW()' });
		expect(await savedCalcPr(await saveXlsx(wb))).toMatchObject({
			calcId: '191029',
			fullCalcOnLoad: '1',
		});
	});

	it('omits transient busy results and requests a recalculation on open', async () => {
		const wb = createWorkbook();
		const sheet = wb.sheets[0]!;
		putCell(sheet, 0, 0, { value: cellError('#BUSY!'), formula: 'FILTERXML(B1,"//item")' });
		putCell(sheet, 0, 1, { value: cellError('#BUSY!') });
		const saved = await saveXlsx(wb);
		const xml = await JSZip.loadAsync(saved).then((zip) =>
			zip.file('xl/worksheets/sheet1.xml')!.async('string'),
		);
		expect(xml).toContain('<c r="A1"><f>_xlfn.FILTERXML(B1,"//item")</f></c>');
		expect(xml).toContain('<c r="B1"/>');
		expect(xml).not.toContain('#BUSY!');
		expect((await savedCalcPr(saved))['fullCalcOnLoad']).toBe('1');
	});

	it('does not set fullCalcOnLoad after an edit the session recalculated', async () => {
		const wb = await loadXlsx(await bytes());
		createEditSession(wb).setCellInput(0, 0, 1, '=A1*3');
		expect(wb.valuesStale).toBeUndefined();
		expect(await savedCalcPr(await saveXlsx(wb))).toEqual({
			calcId: '124519',
			concurrentCalc: '0',
		});
	});

	it('keeps the workbook stale in manual calculation until it is calculated', async () => {
		const wb = await loadXlsx(await bytes());
		const session = createEditSession(wb);
		session.setCalcMode('manual');
		session.setCellValue(0, 0, 0, 5);
		expect((await savedCalcPr(await saveXlsx(wb)))['fullCalcOnLoad']).toBe('1');
		session.calculateNow();
		expect((await savedCalcPr(await saveXlsx(wb)))['fullCalcOnLoad']).toBeUndefined();
	});
});
