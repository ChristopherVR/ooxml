import { expect, it } from 'vitest';
import { book, E, engine, get } from '../test-helpers';

it.each([false, true])('validates DAYS in the workbook date system (1904: %s)', (date1904) => {
	const workbook = book({
		A1: '=DAYS(2957003.75,0)',
		A2: '=DAYS(2957004,0)',
		A3: '=DAYS(2958465.75,0)',
		A4: '=DAYS(2958466,0)',
		A5: '=DAYS(0,2957004)',
		A6: '=DAYS("1904-01-02",0.5)',
		A7: '=DAYS("9999-12-31",0)',
		A8: '=DAYS("1900-01-01",0)',
		A9: '=DAYS(2.25,1.75)',
		A10: '=DAYS("2.75",1.25)',
		A11: '=DAYS(DATE(2024,1,2)+0.25,"2024-01-01 12:00")',
		A12: '=DAYS(0,-0.2)',
		A13: '=DAYS(NA(),1/0)',
		A14: '=DAYS(1/0,NA())',
		A15: '=DAYS(-1,NA())',
		A16: '=DAYS("not a date",NA())',
		A17: '=DAYS(-1,"not a date")',
		A18: '=DAYS("not a date",-1)',
		A19: '=DAYS(,1)',
		A20: '=DAYS(1,"")',
	});
	workbook.date1904 = date1904;
	engine(workbook).recalculateAll();
	const results = [
		2957003,
		date1904 ? E.NUM : 2957004,
		date1904 ? E.NUM : 2958465,
		E.NUM,
		date1904 ? E.NUM : -2957004,
		date1904 ? 1 : 1463,
		date1904 ? 2957003 : 2958465,
		date1904 ? E.VALUE : 1,
		1,
		1,
		1,
		E.NUM,
		E.NA,
		E.DIV0,
		E.NA,
		E.NA,
		E.NUM,
		E.VALUE,
		-1,
		E.VALUE,
	];
	for (const [index, expected] of results.entries()) {
		const address = 'A' + (index + 1);
		expect(get(workbook, address), address).toEqual(expected);
	}
});
