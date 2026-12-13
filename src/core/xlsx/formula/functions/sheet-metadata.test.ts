import { expect, it } from 'vitest';
import { book, E, engine, get, set } from '../test-helpers';

it.each([
	['SHEET()', 1],
	['SHEETS()', 6],
	['SHEET("budget fy")', 2],
	['SHEET("Budget FY ")', E.NA],
	['SHEET(1)', 5],
	['SHEET(TRUE)', 6],
	['SHEET("Private")', 4],
	['SHEET(Hidden!D1)', 3],
	['SHEET(B4)', 1],
	['SHEET({1})', E.NA],
	['SHEET({"Budget FY","Hidden"})', E.NA],
	['SHEET(IF({1,0},1/0,"Hidden"))', E.NA],
	['SHEET(1/0)', E.DIV0],
	['SHEET(MissingName)', E.NAME],
	['SHEETS("Front")', E.NA],
	['SHEETS("")', E.NA],
	['SHEETS(1)', E.NA],
	['SHEETS(TRUE)', E.NA],
	['SHEETS(NA())', E.NA],
	['SHEETS(1/0)', E.DIV0],
	['SHEETS(#REF!)', E.REF],
	['SHEETS(MissingName)', E.NAME],
	['SHEETS(B4)', 1],
	["SHEETS('Budget FY'!B2:B4)", 1],
	['SHEETS(Front:Private!D1)', 4],
	['SHEET(Front:Private!D1)', 1],
	['SHEETS({1,2})', E.NA],
	['SHEETS(IF({1,0},1/0,"Hidden"))', E.NA],
])('matches the Excel 16 sheet metadata result for %s', (formula, expected) => {
	const workbook = book({ B4: '=NA()' }, ['Front', 'Budget FY', 'Hidden', 'Private', '1', 'TRUE']);
	set(workbook, 'A1', `=${formula}`);
	engine(workbook).recalculateAll();
	expect(get(workbook, 'A1')).toEqual(expected);
});
