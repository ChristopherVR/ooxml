import { describe, expect, it } from 'vitest';
import { createEditSession, createWorkbook } from 'ooxml-core/xlsx';
import { linkedWorkbook } from './vba-linked';

function tools() {
	const workbook = createWorkbook({ sheets: ['Data', 'Rates'] });
	workbook.sheets.forEach((sheet, i) => (sheet.codeName = `Sheet${i + 1}`));
	workbook.definedNames.push({ name: 'Rate', formula: 'Rates!$A$2' });
	const edit = createEditSession(workbook);
	edit.setCellInput(1, 0, 0, '10');
	edit.setCellInput(1, 1, 0, '=A1*2');
	return workbook;
}
const cell = (row: number, col: number) => ({ start: { row, col }, end: { row, col } });

describe('linkedWorkbook', () => {
	it('reads values, formulas, formats and regions of a loaded workbook', () => {
		const workbook = tools();
		const linked = linkedWorkbook(workbook, { name: 'Tools.xlsm', isOpen: () => true });
		const rates = linked.sheets()[1]!;
		expect([linked.name(), linked.isAddin!(), linked.activeSheet()]).toEqual([
			'Tools.xlsm',
			false,
			workbook.activeSheet,
		]);
		expect(linked.names!()).toBe(workbook.definedNames);
		expect([rates.name, rates.codeName, rates.index]).toEqual(['Rates', 'Sheet2', 2]);
		expect([rates.read(1, 0), rates.read(9, 9), rates.text!(1, 0)]).toEqual([20, null, '20']);
		expect(rates.formula!(1, 0)?.replace(/^=/u, '')).toBe('A1*2');
		expect(rates.formula!(0, 0)).toBeUndefined();
		expect(rates.formulaR1C1!(1, 0)?.replace(/^=/u, '')).toBe('R[-1]C*2');
		expect(rates.numberFormat!(0, 0)).toBe('General');
		expect(rates.currentRegion!({ row: 0, col: 0 })).toEqual({
			start: { row: 0, col: 0 },
			end: { row: 1, col: 0 },
		});
		expect(rates.protection!(0, 0, 'locked')).toBe(true);
		expect(rates.groups!(cell(0, 0), 'merge')).toEqual([]);
	});

	it('gives the host nothing to write with', () => {
		const port = linkedWorkbook(tools(), { name: 'Tools.xlsm', isOpen: () => true }).sheets()[0]!;
		for (const member of ['write', 'applyStyle', 'activate', 'select', 'rename'])
			expect(port).not.toHaveProperty(member);
	});

	it('refuses the workbook and a sheet a macro kept once it was released', () => {
		let open = true;
		const linked = linkedWorkbook(tools(), { name: 'Tools.xlsm', isOpen: () => open });
		const port = linked.sheets()[1]!;
		expect(port.read(0, 0)).toBe(10);
		open = false;
		const refused = expect.objectContaining({ number: 1004 });
		expect(() => port.read(0, 0)).toThrow(refused);
		expect(() => port.usedRange!()).toThrow(refused);
		expect(() => linked.sheets()).toThrow(refused);
		expect(() => linked.names!()).toThrow(refused);
	});
});
