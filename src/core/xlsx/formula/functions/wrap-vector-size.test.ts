import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { parseRange } from '../../address';
import { loadXlsx } from '../../read';
import { saveXlsx } from '../../write';
import { book, E, engine, get, grid, locate } from '../test-helpers';

it.each([
	{
		name: 'WRAPROWS',
		source: 'A1:A3',
		range: 'D1:F1',
		outside: 'G1',
		values: [[11, 22, 33]],
	},
	{
		name: 'WRAPCOLS',
		source: 'A1:C1',
		range: 'D1:D3',
		outside: 'D4',
		values: [[11], [22], [33]],
	},
])(
	'$name stops at the end of a short vector and keeps the exact spill on reopen',
	async (scenario) => {
		const { name, source, range, outside, values } = scenario;
		const workbook = book(
			{
				A1: 11,
				A2: 22,
				A3: 33,
				B1: 22,
				C1: 33,
				D1: `=${name}(${source},5,"padding")`,
				[outside]: 'Keep this cell',
			},
			['Sheet1'],
		);
		const verify = (saved: typeof workbook) => {
			expect(grid(saved, range)).toEqual(values);
			expect(get(saved, outside)).toBe('Keep this cell');
		};
		const calculate = (saved: typeof workbook) => {
			const calc = engine(saved);
			calc.recalculateAll();
			verify(saved);
			const { sheet, row, col } = locate(saved, 'D1');
			expect(calc.spillRange(sheet, row, col)).toEqual(parseRange(range));
		};

		calculate(workbook);
		const bytes = await saveXlsx(workbook);
		const zip = await JSZip.loadAsync(bytes, { checkCRC32: true });
		const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
		expect(xml).toContain(`<f t="array" ref="${range}"`);
		const reopened = await loadXlsx(bytes);
		verify(reopened);
		calculate(reopened);
	},
);

it('keeps exact-size vectors and still pads a genuinely short final row or column', () => {
	const workbook = book({
		A1: 11,
		B1: 22,
		C1: 33,
		D2: '=WRAPROWS(A1:C1,3)',
		D4: '=WRAPROWS(A1:C1,2)',
		D7: '=WRAPROWS(A1:C1,5)',
		H1: '=WRAPCOLS(A1:C1,2,"padding")',
		H4: '=WRAPCOLS(A1:C1,0)',
		H5: '=WRAPROWS(A1:B2,2)',
		H7: '=WRAPCOLS(A1:C1,5)',
	});
	engine(workbook).recalculateAll();
	expect(grid(workbook, 'D2:G2')).toEqual([[11, 22, 33, null]]);
	expect(grid(workbook, 'D4:E5')).toEqual([
		[11, 22],
		[33, E.NA],
	]);
	expect(grid(workbook, 'H1:I2')).toEqual([
		[11, 33],
		[22, 'padding'],
	]);
	expect(get(workbook, 'H4')).toEqual(E.NUM);
	expect(get(workbook, 'H5')).toEqual(E.VALUE);
	expect(grid(workbook, 'D7:G7')).toEqual([[11, 22, 33, null]]);
	expect(grid(workbook, 'H7:H10')).toEqual([[11], [22], [33], [null]]);
});
