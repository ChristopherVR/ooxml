import { describe, expect, it } from 'vitest';
import { openFormulaToExcel } from './formula-read';
import { excelToOpenFormula } from './formula-write';

describe('Excel to OpenFormula', () => {
	it.each([
		['A1+B2', '[.A1]+[.B2]'],
		['SUM(A1:B2,C3)', 'SUM([.A1:.B2];[.C3])'],
		['$A$1+A$2', '[.$A$1]+[.A$2]'],
		["'My Sheet'!A1:B2", "[$'My Sheet'.A1:.B2]".replace('$', '')],
		['Data!A1', '[Data.A1]'],
		['SUM(A:A)+SUM(1:2)', 'SUM([.A:.A])+SUM([.1:.2])'],
		['Rate*2', '$$Rate*2'],
		['"a,b"&"it""s"', '"a,b"&"it""s"'],
		['XLOOKUP(1,A1:A2,B1:B2)', 'COM.MICROSOFT.XLOOKUP(1;[.A1:.A2];[.B1:.B2])'],
		['STDEV.S(A1:A2)', 'STDEV([.A1:.A2])'],
		['SUM({1,2;3,4})', 'SUM({1;2|3;4})'],
		['A1<>2', '[.A1]<>2'],
		['IF(A1>1,"x",TRUE)', 'IF([.A1]>1;"x";TRUE)'],
		['2%+1E3', '2%+1E3'],
		['#REF!+1', '#REF!+1'],
	])('writes %s', (excel, of) => {
		expect(excelToOpenFormula(excel)).toBe(of);
	});

	it('declines syntax OpenFormula has no equal for', () => {
		expect(excelToOpenFormula('Table1[Col]')).toBeUndefined();
		expect(excelToOpenFormula('A1#')).toBeUndefined();
		expect(excelToOpenFormula('1+')).toBeDefined();
		expect(excelToOpenFormula('"open')).toBeUndefined();
	});

	it('reads what it writes', () => {
		for (const excel of [
			'SUM(A1:B2,C3)*Rate',
			"'My Sheet'!A1+Data!$B$2:$C$3",
			'XLOOKUP(1,A:A,B:B)',
			'IF(A1="x;y",{1,2;3,4},0)',
		]) {
			const written = excelToOpenFormula(excel) as string;
			expect(openFormulaToExcel(written)).toBe(excel);
		}
	});
});

describe('OpenFormula to Excel', () => {
	it('reads LibreOffice and Excel spellings', () => {
		expect(openFormulaToExcel('[.A1]!([.B1:.B3])')).toBe('A1 (B1:B3)');
		expect(openFormulaToExcel('COM.MICROSOFT.IFS([.A1]>1;"a")')).toBe('IFS(A1>1,"a")');
		expect(openFormulaToExcel('ORG.LIBREOFFICE.FOO(1)')).toBe('FOO(1)');
		expect(openFormulaToExcel('LET(_xlpm.x;1;_xlpm.x+1)')).toBe('LET(x,1,x+1)');
		expect(openFormulaToExcel('[Data.A1:Other.B2]')).toBe('Data:Other!A1:B2');
		expect(openFormulaToExcel('[.#REF!]')).toBe('#REF!');
	});

	it('refuses unreadable references', () => {
		expect(openFormulaToExcel('[bad')).toBeUndefined();
		expect(openFormulaToExcel('[.1A]')).toBeUndefined();
		expect(openFormulaToExcel('"open')).toBeUndefined();
	});
});
