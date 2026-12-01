// `#SPILL!` and `#CALC!` have no cell-XML form: Excel stores the cell as `#VALUE!` with a vm that
// points at an `_error` rich value ([MS-XLSX] 2.3.6.1.3), errorType 8 for `#SPILL!` (which also
// carries the spill's `colOffset` and `rwOffset`) and 13 for `#CALC!`. Stored as a bare `#VALUE!`,
// a workbook read back without recalculating showed `#VALUE!` where the engine had shown them.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { getCell } from '../cells';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/load';
import { createWorkbook } from '../workbook';
import { saveXlsx } from './save';

async function part(bytes: Uint8Array, name: string): Promise<string> {
	return (await (await JSZip.loadAsync(bytes)).file(name)?.async('string')) ?? '';
}

/** A1 is a blocked spill (`#SPILL!`), C1 an empty FILTER (`#CALC!`), E1 an IMAGE (`#BLOCKED!`). */
function book() {
	const wb = createWorkbook();
	const s = createEditSession(wb);
	s.setCellValue(0, 1, 0, 'x');
	s.setCellInput(0, 0, 0, '=SEQUENCE(3)');
	s.setRangeValues(0, { row: 0, col: 1 }, [[1], [2], [3]]);
	s.setCellInput(0, 0, 2, '=FILTER(B1:B3,B1:B3>100)');
	s.setCellInput(0, 0, 4, '=IMAGE("https://example.test/image.png")');
	return wb;
}

const value = (wb: ReturnType<typeof createWorkbook>, col: number) =>
	getCell(wb.sheets[0]!, 0, col)?.value;

describe('rich error values', () => {
	it('computes the errors live', () => {
		const wb = book();
		expect(value(wb, 0)).toEqual({ error: '#SPILL!' });
		expect(value(wb, 2)).toEqual({ error: '#CALC!' });
		expect(value(wb, 4)).toEqual({ error: '#BLOCKED!' });
	});

	it('reads #SPILL! and #CALC! back after a save', async () => {
		const back = await loadXlsx(await saveXlsx(book()));
		expect(value(back, 0)).toEqual({ error: '#SPILL!' });
		expect(value(back, 2)).toEqual({ error: '#CALC!' });
		expect(value(back, 4)).toEqual({ error: '#BLOCKED!' });
	});

	it('stores them as #VALUE! cells with a vm to an _error rich value', async () => {
		const bytes = await saveXlsx(book());
		const sheet = await part(bytes, 'xl/worksheets/sheet1.xml');
		expect(sheet).toMatch(/<c r="A1" t="e" cm="1" vm="\d+">.*?<v>#VALUE!<\/v><\/c>/);
		expect(sheet).toMatch(/<c r="C1" t="e"( cm="1")? vm="\d+">.*?<v>#VALUE!<\/v><\/c>/);
		const structures = await part(bytes, 'xl/richData/rdrichvaluestructure.xml');
		expect(structures).toContain(
			'<s t="_error"><k n="colOffset" t="i"/><k n="errorType" t="i"/><k n="rwOffset" t="i"/></s>',
		);
		expect(structures).toContain('<s t="_error"><k n="errorType" t="i"/></s>');
		const values = await part(bytes, 'xl/richData/rdrichvalue.xml');
		expect(values).toMatch(/<rv s="\d+"><v>0<\/v><v>8<\/v><v>0<\/v><\/rv>/);
		expect(values).toMatch(/<rv s="\d+"><v>13<\/v><\/rv>/);
		expect(values).toMatch(/<rv s="\d+"><v>10<\/v><\/rv>/);
	});

	it('keeps the rich-data parts byte for byte on a resave', async () => {
		const first = await loadXlsx(await saveXlsx(book()));
		const again = await loadXlsx(await saveXlsx(first));
		const parts = [...first.source!.parts.keys()].filter(
			(name) => name.includes('/richData/') || name === 'xl/metadata.xml',
		);
		expect(parts.length).toBeGreaterThan(0);
		for (const name of parts)
			expect(again.source!.parts.get(name), name).toEqual(first.source!.parts.get(name));
		expect(value(again, 0)).toEqual({ error: '#SPILL!' });
		expect(value(again, 2)).toEqual({ error: '#CALC!' });
	});
});
