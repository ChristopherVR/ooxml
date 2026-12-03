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

	// Excel 16's own .ods export (probe-function-names.ps1) is the source of these pairs.
	it.each([
		['NORM.DIST(0.5,0,1,TRUE)', 'NORMDIST(0.5;0;1;TRUE)'],
		['NORM.S.DIST(0.5,TRUE)', 'COM.MICROSOFT.NORM.S.DIST(0.5;TRUE)'],
		['NORM.S.INV(0.5)', 'LEGACY.NORMSINV(0.5)'],
		['T.DIST(1,5,TRUE)', 'COM.MICROSOFT.T.DIST(1;5;TRUE)'],
		['T.INV.2T(0.5,5)', 'TINV(0.5;5)'],
		['CHISQ.DIST(1,5,TRUE)', 'CHISQDIST(1;5;TRUE)'],
		['CHISQ.DIST.RT(1,5)', 'LEGACY.CHIDIST(1;5)'],
		['CHIDIST(1,5)', 'LEGACY.CHIDIST(1;5)'],
		['F.DIST(1,5,5,TRUE)', 'FDIST(1;5;5;TRUE)'],
		['F.DIST.RT(1,5,5)', 'LEGACY.FDIST(1;5;5)'],
		['F.INV.RT(0.5,5,5)', 'LEGACY.FINV(0.5;5;5)'],
		['BINOM.INV(5,0.5,0.5)', 'CRITBINOM(5;0.5;0.5)'],
		['BETA.DIST(0.5,2,3,TRUE)', 'BETADIST(0.5;2;3;0;1;TRUE)'],
		['BETADIST(0.5,2,3)', 'COM.MICROSOFT.BETADIST(0.5;2;3)'],
		['NEGBINOM.DIST(1,2,0.5,TRUE)', 'COM.MICROSOFT.NEGBINOM.DIST(1;2;0.5;TRUE)'],
		['RANK.EQ(1,A1:A2)', 'RANK(1;[.A1:.A2])'],
		['PERCENTILE.EXC(A1:A2,0.5)', 'COM.MICROSOFT.PERCENTILE.EXC([.A1:.A2];0.5)'],
		['SKEW.P(A1:A2)', 'SKEWP([.A1:.A2])'],
		['FORMULATEXT(A1)', 'FORMULA([.A1])'],
		['IFNA(A1,2)', 'IFNA([.A1];2)'],
		['XOR(TRUE,FALSE)', 'XOR(TRUE;FALSE)'],
		['DAYS(A2,A1)', 'DAYS([.A2];[.A1])'],
		['CEILING(1.2,1)', 'COM.MICROSOFT.CEILING(1.2;1)'],
		['SUM((A1,B1))', 'SUM(([.A1]~[.B1]))'],
		['SUM(A1:B2 B1:C3)', 'SUM([.A1:.B2]![.B1:.C3])'],
	])('writes the function names of %s', (excel, of) => {
		expect(excelToOpenFormula(excel)).toBe(of);
	});

	it('keeps the value of functions ODFF cannot say', () => {
		expect(excelToOpenFormula('CEILING.MATH(1.2)')).toBeUndefined();
		expect(excelToOpenFormula('FLOOR.MATH(1.2,1,1)')).toBeUndefined();
		expect(excelToOpenFormula('BETA.DIST(0.5,2,3,TRUE,0)')).toBeUndefined();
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
		expect(openFormulaToExcel('LET(_xlpm.x;1;_xlpm.x+1)')).toBe('LET(x,1,x+1)');
		expect(openFormulaToExcel('[Data.A1:Other.B2]')).toBe('Data:Other!A1:B2');
		expect(openFormulaToExcel('[.#REF!]')).toBe('#REF!');
	});

	it.each([
		['LEGACY.CHIDIST(1;5)', 'CHIDIST(1,5)'],
		['LEGACY.NORMSINV(0.5)', 'NORMSINV(0.5)'],
		['FORMULA([.A1])', 'FORMULATEXT(A1)'],
		['CHISQDIST(1;5;TRUE)', 'CHISQ.DIST(1,5,TRUE)'],
		['FDIST(1;5;5;TRUE)', 'F.DIST(1,5,5,TRUE)'],
		['LEGACY.FDIST(1;5;5)', 'FDIST(1,5,5)'],
		['FINV(0.5;5;5)', 'F.INV(0.5,5,5)'],
		['BETADIST(0.5;2;3;0;1;TRUE)', 'BETA.DIST(0.5,2,3,0,1,TRUE)'],
		['COM.MICROSOFT.BETADIST(0.5;2;3)', 'BETADIST(0.5,2,3)'],
		['CEILING(1.2)', 'CEILING.MATH(1.2)'],
		['COM.MICROSOFT.CEILING(1.2;1)', 'CEILING(1.2,1)'],
		['SKEWP([.A1:.A2])', 'SKEW.P(A1:A2)'],
		['ORG.LIBREOFFICE.FORECAST.ETS.ADD(1;[.A1:.A2];[.B1:.B2])', 'FORECAST.ETS(1,A1:A2,B1:B2)'],
		['COM.MICROSOFT.SINGLE(COM.MICROSOFT.IFS(TRUE;1))', 'SINGLE(IFS(TRUE,1))'],
		['SUM(([.A1]~[.B1]))', 'SUM((A1,B1))'],
	])('reads the function names of %s', (of, excel) => {
		expect(openFormulaToExcel(of)).toBe(excel);
	});

	it('refuses functions Excel has no equal for', () => {
		expect(openFormulaToExcel('ORG.OPENOFFICE.EASTERSUNDAY(2020)')).toBeUndefined();
		expect(openFormulaToExcel('ORG.LIBREOFFICE.RAWSUBTRACT(1;2)')).toBeUndefined();
	});

	it('refuses unreadable references', () => {
		expect(openFormulaToExcel('[bad')).toBeUndefined();
		expect(openFormulaToExcel('[.1A]')).toBeUndefined();
		expect(openFormulaToExcel('"open')).toBeUndefined();
	});
});
