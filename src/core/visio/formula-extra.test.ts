import { describe, expect, it } from 'vitest';
import { analyzeVisioFormula, evaluateVisioFormula, type VisioFormulaValue } from './formula';

const cells: Record<string, VisioFormulaValue> = {
	width: { value: 3, unit: 'length' },
	pinx: { value: 5, unit: 'length' },
	piny: { value: 4, unit: 'length' },
	locpinx: { value: 1, unit: 'length' },
	locpiny: { value: 1, unit: 'length' },
	angle: { value: Math.PI / 2, unit: 'angle' },
	'user.target': { value: 7, unit: 'scalar' },
	'user.name': { value: 7, unit: 'scalar' },
};
const resolve = (reference: { shapeId?: string; cell: string }): VisioFormulaValue => {
	const value =
		cells[
			`${reference.shapeId ? `sheet${reference.shapeId}!` : ''}${reference.cell.toLowerCase()}`
		];
	if (!value) throw new Error(`Unknown cell ${reference.cell}`);
	return value;
};
const run = (source: string, table = resolve) => evaluateVisioFormula(source, table);
const number = (source: string) => run(source).value;

describe('LANGUAGE', () => {
	it.each([
		['LANGUAGE("en-us")', 1033],
		['LANGUAGE("es-es")', 3082],
		['LANGUAGE("NL-nl")', 1043],
		['LANGUAGE("1033")', 1033],
		['LANGUAGE("en-"&UPPER("gb"))', 2057],
		['LANGUAGE("es-ES")=LANGUAGE("3082")', 1],
	])('resolves %s to a scalar', (formula, value) => {
		expect(analyzeVisioFormula(formula).unsupportedFunctions).toEqual([]);
		expect(run(formula)).toEqual({ value, unit: 'scalar' });
	});

	it('does not guess neutral or unknown locales or truncate invalid inputs', () => {
		for (const input of ['en', 'xx-XX', '1033.5', '1033foo', '']) {
			expect(() => run(`LANGUAGE("${input}")`)).toThrow(/locale/);
		}
		expect(() => run('LANGUAGE()')).toThrow(/argument count/);
		expect(() => run('LANGUAGE("en-us","es-es")')).toThrow(/argument count/);
	});
});

describe('STRSAMEEX', () => {
	it.each([
		['STRSAMEEX("Draft","DRAFT",0,1)', 1],
		['STRSAMEEX("Draft","DRAFT",0,0)', 0],
		['STRSAMEEX(UNICHAR(65313),"A",0,0)', 0],
		['STRSAMEEX(UNICHAR(65313),"A",0,131072)', 1],
		['STRSAMEEX(UNICHAR(65313),"a",0,131072)', 0],
		['STRSAMEEX(UNICHAR(65313),"a",0,131073)', 1],
		['STRSAMEEX("A"&UNICHAR(12288)&"B","A B",0,131072)', 1],
		['STRSAMEEX(UNICHAR(65281),"!",0,131072)', 1],
		['STRSAMEEX("A"&UNICHAR(65281),"A",0,131072)', 0],
	])('matches native invariant-culture comparisons for %s', (formula, expected) => {
		expect(number(formula)).toBe(expected);
	});

	it('does not guess kana, other flags or explicit locale collation', () => {
		expect(() => run('STRSAMEEX("a","A",1033,1)')).toThrow(/locale/);
		expect(() => run('STRSAMEEX("a","A",0,65536)')).toThrow(/flags/);
		expect(() => run('STRSAMEEX("a","A",0,1IN)')).toThrow(/flags/);
		expect(() => run('STRSAMEEX(UNICHAR(65398),UNICHAR(12459),0,131072)')).toThrow(/ASCII/);
		expect(() => run('STRSAMEEX(UNICHAR(9312),"1",0,131072)')).toThrow(/ASCII/);
	});

	it('compares with Windows NORM flags', () => {
		expect(number('STRSAMEEX("abc","ABC",0)')).toBe(0);
		expect(number('STRSAMEEX("abc","ABC",1)')).toBe(1);
		expect(number('STRSAMEEX("cafe","café",2)')).toBe(1);
		expect(number('STRSAMEEX("cafe","café",0)')).toBe(0);
		expect(number('STRSAMEEX("a-b c","abc",4)')).toBe(1);
		expect(number('STRSAMEEX("A-B","ab",5)')).toBe(1);
	});
	it('refuses unrecorded flags, a locale and bad arguments', () => {
		expect(() => run('STRSAMEEX("a","a",65536)')).toThrow(/kana or width/);
		expect(() => run('STRSAMEEX("a","a",1,1033)')).toThrow(/locale/);
		expect(() => run('STRSAMEEX("a","a",-1)')).toThrow(/whole number/);
		expect(() => run('STRSAMEEX("a","a",1.5)')).toThrow(/whole number/);
		expect(() => run('STRSAMEEX("a","a")')).toThrow(/argument count/);
		expect(analyzeVisioFormula('STRSAMEEX("a","a",1)').unsupportedFunctions).toEqual([]);
	});
});

describe('FORMAT', () => {
	const len = (picture: string, value: string) => `LEN(FORMAT(${value},"${picture}"))`;
	it('applies numeric pictures', () => {
		expect(number(len('0.00', '3.14159'))).toBe(4);
		expect(number(len('0.00', '2'))).toBe(4);
		expect(number(len('0.##', '2'))).toBe(1);
		expect(number(len('0.##', '2.5'))).toBe(3);
		expect(number(len('#,##0', '1234567'))).toBe(9);
		expect(number(len('000', '7'))).toBe(3);
		expect(number(len('0.00', '-1.005'))).toBe(5);
		expect(number('STRSAME(FORMAT(1234.5,"#,##0.00"),"1,234.50")')).toBe(1);
		expect(number('STRSAME(FORMAT(-2.5,"0"),"-3")')).toBe(1);
	});
	it('refuses pictures and values outside the subset', () => {
		for (const picture of [
			'yyyy',
			'0.00E+00',
			'0;-0',
			'x0',
			'#.##',
			',0',
			'0,',
			'0#',
			'0%',
			'0.0%',
		])
			expect(() => run(`LEN(FORMAT(1,"${picture}"))`), picture).toThrow(/FORMAT picture/);
		// Visio keeps the unit of a percentage: this one is "25.00".
		expect(() => run('LEN(FORMAT(25%,"0.00"))')).toThrow(/unit of its own/);
		expect(() => run('LEN(FORMAT(Width,"0"))')).toThrow(/plain number/);
		expect(() => run('LEN(FORMAT(1))')).toThrow(/argument count/);
		expect(() => run('FORMAT(1,"0")')).toThrow(/does not return a number/);
	});
});

describe('DATE', () => {
	it('returns an OLE date serial that cannot pass as a plain number', () => {
		expect(run('DATE(1899,12,30)')).toEqual({ value: 0, unit: 'time' });
		expect(run('DATE(2000,1,1)')).toEqual({ value: 36526, unit: 'time' });
		expect(run('DATE(2000,3,1)-DATE(2000,2,1)')).toEqual({ value: 29, unit: 'time' });
		expect(() => run('DATE(2000,3,1)+1')).toThrow(/Incompatible/);
	});
	it('keeps out-of-scope year aliases, missing arguments and units unsupported', () => {
		expect(() => run('DATE(0,1,1)')).toThrow();
		expect(() => run('DATE(2000,1)')).toThrow(/argument count/);
		expect(() => run('DATE(1 in,1,1)')).toThrow(/plain/);
		expect(number('MONTH(IFERROR(DATE(2001,2,29),DATE(2000,1,1)))')).toBe(3);
	});
});

describe('bounded ShapeSheet DATETIME', () => {
	it('preserves the date and time in the Microsoft-documented OLE serial example', () => {
		expect(run('DATETIME(35580.6337)')).toEqual({ value: 35580.6337, unit: 'time' });
		expect(analyzeVisioFormula('DATETIME(35580.6337)').unsupportedFunctions).toEqual([]);
		expect(number('YEAR(DATETIME(35580.6337))')).toBe(1997);
		expect(number('DAY(DATETIME(35580.6337))')).toBe(30);
		expect(number('HOUR(DATETIME(35580.6337))')).toBe(15);
		expect(number('MINUTE(DATETIME(35580.6337))')).toBe(12);
		expect(number('SECOND(DATETIME(35580.6337))')).toBe(32);
	});

	it('retains the DATE type and handles the canonical epoch and final day', () => {
		expect(run('DATETIME(0)')).toEqual({ value: 0, unit: 'time' });
		expect(run('DATETIME(2958465.75)')).toEqual({ value: 2958465.75, unit: 'time' });
		expect(run('DATETIME(DATE(2000,2,29)+TIME(12,0,0))')).toEqual({
			value: 36585.5,
			unit: 'time',
		});
	});

	it('returns a value error when no datetime is supplied', () => {
		expect(number('IFERROR(DATETIME(),77)')).toBe(77);
		expect(number('IFERROR(DATETIME(""),77)')).toBe(77);
	});

	it('parses year-first clock text with desktop Visio calendar bounds', () => {
		expect(number('DATETIME("2026-06-06 12:15:30")')).toBeCloseTo(46179.5107638889, 8);
		expect(number('DATETIME("2026-6-6 4:5")')).toBeCloseTo(46179.1701388889, 8);
		expect(number('DATETIME("2024-02-29")')).toBe(45351);
		expect(number('SECOND(DATETIME("8900-01-01 23:59:59"))')).toBe(59);
		for (const text of ['2023-02-29', '8900-01-02', '2026-06-06 24:00:00'])
			expect(number('IFERROR(DATETIME("' + text + '"),-1)')).toBe(-1);
	});

	it.each(['"05/30/1997"', '-1', '2958466', '1 in', '1,1033'])(
		'leaves undocumented or unimplemented input %s unsupported instead of guessing',
		(arg) => {
			expect(() => run('IFERROR(DATETIME(' + arg + '),77)')).toThrow(
				expect.objectContaining({ code: 'unsupported' }),
			);
		},
	);
});

describe('fixed-width ISO ShapeSheet date text', () => {
	it.each([
		['DATETIME("2024-02-29T23:59:59")', 45351 + 86399 / 86400],
		['DATETIME("1899-12-30T00:00:01")', 1 / 86400],
		['DATETIME("8900-01-02T00:00:00")', 2556701],
		['DATETIME("9999-12-31T23:59:59")', 2958465 + 86399 / 86400],
		['DATEVALUE("9999-12-31T23:59:59")', 2958465],
		['DATEVALUE("2024-02-29T23:59:59")', 45351],
		['TIMEVALUE("2024-02-29T03:15:30")', 11730 / 86400],
		['WEEKDAY("2026-12-09T14:30:15")', 3],
		['DAY("2024-02-29T14:30:15")', 29],
		['YEAR("2024-02-29T14:30:15")', 2024],
		['MONTH("2024-02-29T14:30:15")', 2],
		['DAYOFYEAR("2024-02-29T14:30:15")', 60],
		['HOUR("2024-02-29T14:30:15")', 14],
		['MINUTE("2024-02-29T14:30:15")', 30],
		['SECOND("2024-02-29T14:30:15")', 15],
	] as const)('evaluates %s as in desktop Visio', (formula, expected) => {
		expect(number(formula)).toBeCloseTo(expected, 8);
	});

	it.each([
		'2024-02-29t23:59:59',
		'2024-02-29T04:05',
		'2024-02-29T04:05   ',
		'2024-2-9T04:05:00',
		'2024-02-29T23:59:59Z',
		'2024-02-29T23:59:59+01:00',
		'2024-02-29T23:59:59.12345',
		'2023-02-29T23:59:59',
		'2024-02-29T24:00:00',
		'1899-12-29T23:59:59',
	])('does not alter a cached value outside the verified subset: %s', (text) => {
		expect(() => run('IFERROR(DATETIME("' + text + '"),-1)')).toThrow(
			expect.objectContaining({ code: 'unsupported' }),
		);
	});
});

describe('bounded native DATEVALUE', () => {
	it.each([
		['DATEVALUE(0.9999996)', 0],
		['DATEVALUE(1.9999996)', 1],
		['DATEVALUE(35580.6337)', 35580],
		['DATEVALUE(2958465.999)', 2958465],
		['DATEVALUE(1,)', 1],
		['DATEVALUE(DATE(2020,2,29))', 43890],
		['DATEVALUE(TIME(14,30,0))', 0],
		['DATEVALUE("1899-12-30")', 0],
		['DATEVALUE("  2020-2-29  ")', 43890],
		['DATEVALUE("2020-"&"02-29")', 43890],
		['DATEVALUE("1900-02-28")', 60],
		['DATEVALUE("2099-12-31")', 73050],
		['DATEVALUE("2400-2-29 1:9:8")', 182682],
		['DATEVALUE("8000-12-31  23:59:59")', 2228346],
		['DATEVALUE("8900-01-01 23:59:59")', 2556700],
	] as const)('%s removes the time without losing the date type', (formula, value) => {
		expect(run(formula)).toEqual({ value, unit: 'time' });
		expect(analyzeVisioFormula(formula).unsupportedFunctions).toEqual([]);
	});

	it.each([
		'""',
		'" "',
		'"1900-02-29"',
		'"2020-02-30"',
		'"2021-02-29"',
		'"2020-00-31"',
		'"2020-13-01"',
		'"2020-02-29 24:00"',
		'"2020-02-29 23:59:60"',
		'"8900-01-02"',
		'"9999-12-31"',
	])('returns a native value error for a blank or invalid supported date %s', (quoted) => {
		expect(() => run('DATEVALUE(' + quoted + ')')).toThrow(
			expect.objectContaining({ code: 'value' }),
		);
		expect(number('IFERROR(DATEVALUE(' + quoted + '),-1)')).toBe(-1);
	});

	it.each([
		'"-1/-2/2026"',
		'"02/03/2004"',
		'"0001-01-01"',
		'"1600-02-29"',
		'"1899-12-29"',
		'2 in',
		'-1.25',
		'2958466',
		'1,1033',
	])(
		'does not write guessed values for unverified locale and noncanonical cache inputs %s',
		(arg) => {
			expect(() => run('IFERROR(DATEVALUE(' + arg + '),-1)')).toThrow(
				expect.objectContaining({ code: 'unsupported' }),
			);
		},
	);

	it('feeds the calendar and clock readers with the same typed day', () => {
		expect(number('YEAR(DATEVALUE("2000-02-29"))')).toBe(2000);
		expect(number('MONTH(DATEVALUE("2000-02-29"))')).toBe(2);
		expect(number('DAY(DATEVALUE("2000-02-29"))')).toBe(29);
		expect(number('SECOND(DATEVALUE(36585.999999999))')).toBe(0);
	});
});

describe('bounded native WEEKDAY', () => {
	it.each([
		['WEEKDAY(0.999999)', 6],
		['WEEKDAY(1.999999)', 7],
		['WEEKDAY(2.999999)', 1],
		['WEEKDAY(3)', 2],
		['WEEKDAY(4)', 3],
		['WEEKDAY(5)', 4],
		['WEEKDAY(6)', 5],
		['WEEKDAY(35880.6337)', 4],
		['WEEKDAY(2958465.999999)', 5],
		['WEEKDAY(1,)', 7],
		['WEEKDAY(DATE(2000,2,29))', 2],
		['WEEKDAY(DATE(2020,2,29)+TIME(14,30,0))', 6],
		['WEEKDAY("1999-05-30")', 7],
		['WEEKDAY("2000-02-"&29)', 2],
		['WEEKDAY("2026-12-09 23:59:59")', 3],
		['WEEKDAY("8900-01-01 23:59:59")', 5],
	] as const)('%s returns a Monday-based weekday without rounding the day', (formula, expected) => {
		expect(run(formula)).toEqual({ value: expected, unit: 'scalar' });
		expect(analyzeVisioFormula(formula).unsupportedFunctions).toEqual([]);
	});

	it.each(['-0.25', '-1', '4294967295.1', '4294967296', '""', '"2020-02-30"', '"8900-01-02"'])(
		'keeps a native value error available to IFERROR (%s)',
		(arg) => {
			expect(number('IFERROR(WEEKDAY(' + arg + '),77)')).toBe(77);
		},
	);

	it.each([
		'"02/03/2004"',
		'"1800-12-29"',
		'DATE(1800,1,1)',
		'1 in',
		'1 deg',
		'1,1033',
		'2958466',
		'4294967295',
	])('does not guess a weekday or trigger IFERROR outside the verified scope (%s)', (arg) => {
		expect(() => run('IFERROR(WEEKDAY(' + arg + '),77)')).toThrow(
			expect.objectContaining({ code: 'unsupported' }),
		);
	});
});

describe('numeric Gregorian date components', () => {
	// Native Visio 16 ShapeSheet cells, recorded with record-visio-formula-functions.ps1.
	it.each([
		['YEAR(DATE(2024,2,29))', 2024],
		['MONTH(DATE(2024,2,29))', 2],
		['DAY(DATE(2024,2,29))', 29],
		['DAYOFYEAR(DATE(2024,2,29))', 60],
		['YEAR(0)', 1899],
		['DAYOFYEAR(0)', 364],
		['DAY(0.99999999999)', 30],
		['DAY(1.9)', 31],
		['DAY(36585.99999999)', 29],
		['YEAR(2958466)', 10000],
	] as const)('%s returns %s', (formula, expected) => {
		expect(run(formula)).toEqual({ value: expected, unit: 'scalar' });
		expect(analyzeVisioFormula(formula).unsupportedFunctions).toEqual([]);
	});

	it('reports native invalid negative numeric dates and refuses unverified argument types', () => {
		expect(number('IFERROR(DAY(-1.5),-1)')).toBe(-1);
		expect(() => run('DAY()')).toThrow(/argument count/);
		expect(() => run('MONTH(0,1033)')).toThrow(/unsupported|locale/i);
		expect(() => run('DAY(1 in)')).toThrow(/date serial/);
	});
});

describe('calendar components on unambiguous Gregorian date text', () => {
	it.each([
		['YEAR("2024-02-29")', 2024],
		['MONTH("2024-2-9")', 2],
		['DAY("2024-02-29 23:59:59")', 29],
		['YEAR(LEFT("2024-02-29 12:00:00",10))', 2024],
		['YEAR("8900-01-01")', 8900],
		['DAYOFYEAR("2024-02-29 23:59:59")', 60],
		['DAYOFYEAR("2023-12-31")', 365],
		['DAYOFYEAR("2024-12-31")', 366],
		['DAYOFYEAR(LEFT("2024-01-01 12:00:00",10))', 1],
	] as const)('%s returns %s without rounding the clock', (formula, day) => {
		expect(run(formula)).toEqual({ value: day, unit: 'scalar' });
	});
	it('rejects invalid dates and does not guess locale-dependent formats or LCIDs', () => {
		expect(number('IFERROR(DAYOFYEAR("2023-02-29"),-1)')).toBe(-1);
		expect(number('IFERROR(DAY("2023-02-29"),-1)')).toBe(-1);
		expect(number('IFERROR(DAY("2024-01-01 24:00:00"),-1)')).toBe(-1);
		expect(number('IFERROR(YEAR("8900-01-02"),-1)')).toBe(-1);
		expect(() => run('DAYOFYEAR("02/03/2024")')).toThrow(/locale-dependent/);
		expect(() => run('DAYOFYEAR("02/29/2024",1041)')).toThrow(/locale/);
	});
});

describe('DAYOFYEAR numeric date text with a verified locale', () => {
	it.each([
		['DAYOFYEAR("03/04/2024",1033)', 64],
		['DAYOFYEAR("03/04/2024",2057)', 94],
		['DAYOFYEAR("29.02.2024 23:59:59",1031)', 60],
		['DAYOFYEAR("29/02/2024",1036)', 60],
		['DAYOFYEAR("29-02-2024",1036)', 60],
		['DAYOFYEAR("2024-02-29",1036)', 60],
		['DAYOFYEAR("13/04/2024",1033)', 104],
		['DAYOFYEAR("04/13/2024",2057)', 104],
		['DAYOFYEAR("02.29.2024",1031)', 60],
		['DAYOFYEAR("02/29/2024",1036)', 60],
		['IFERROR(DAYOFYEAR("02/29/2023",1033),-459)', -459],
		['IFERROR(DAYOFYEAR("29/02/2023",2057),-459)', -459],
		['IFERROR(DAYOFYEAR("02/29/2024 24:01:01",1033),-459)', -459],
		['DAYOFYEAR("4/3/2024 7:5",1033)', 94],
		['DAYOFYEAR(" 3/4/2024 ",2057)', 94],
	] as const)('%s matches desktop Visio', (formula, expected) => {
		expect(run(formula)).toEqual({ value: expected, unit: 'scalar' });
	});

	it('does not guess unsupported locales, name-based dates, or other date functions', () => {
		expect(() => run('IFERROR(DAYOFYEAR("29/02/2024",1041),-1)')).toThrow(/locale/);
		expect(() => run('IFERROR(DAYOFYEAR("29 February 2024",2057),-1)')).toThrow(/locale/);
		expect(() => run('IFERROR(DAYOFYEAR("3/4/2024",),-1)')).toThrow(/locale/);
		expect(() => run('IFERROR(DAY("3/4/2024",1033),-1)')).toThrow(/locale/);
	});
});

describe('ShapeSheet date and clock parts with an omitted locale', () => {
	it.each([
		['YEAR("2024-02-29",)', 2024],
		['MONTH("2024-02-29",)', 2],
		['DAY("2024-02-29",)', 29],
		['DAYOFYEAR("2024-02-29",)', 60],
		['HOUR("2024-02-29 13:24:36",)', 13],
		['MINUTE("2024-02-29 13:24:36",)', 24],
		['SECOND("2024-02-29 13:24:36",)', 36],
	] as const)('%s returns the native result %s', (formula, expected) => {
		expect(run(formula)).toEqual({ value: expected, unit: 'scalar' });
	});
});

describe('numeric ShapeSheet clock components', () => {
	// Native Visio 16 ShapeSheet ResultStrU values.
	it.each([
		['HOUR(45292.5)', 12],
		['MINUTE(0.25+30/1440)', 30],
		['SECOND(42/86400)', 42],
		['SECOND(0.5/86400)', 1],
		['SECOND(30.5/86400)', 30],
		['SECOND(30.5001/86400)', 31],
		['HOUR(3599.5/86400)', 1],
		['MINUTE(3599.5/86400)', 0],
		['SECOND(3599.5/86400)', 0],
		['HOUR(0.99999999)', 24],
		['MINUTE(0.99999999)', 0],
		['SECOND(0.99999999)', 0],
		['HOUR(DATE(2024,2,29))', 0],
		['HOUR(4294967295)', 0],
	] as const)('%s returns %s', (formula, expected) => {
		expect(run(formula)).toEqual({ value: expected, unit: 'scalar' });
		expect(analyzeVisioFormula(formula).unsupportedFunctions).toEqual([]);
	});

	it('reports invalid negative numeric serials and refuses unverified argument types', () => {
		expect(number('IFERROR(SECOND(-0.25),-1)')).toBe(-1);
		expect(number('IFERROR(HOUR(4294967295.25),-1)')).toBe(-1);
		expect(() => run('HOUR()')).toThrow(/argument count/);
		expect(() => run('HOUR("06.00")')).toThrow(/unsupported|locale/i);
		expect(() => run('MINUTE(0,1033)')).toThrow(/unsupported|locale/i);
		expect(() => run('SECOND(1 in)')).toThrow(/date serial/);
	});
});

describe('ShapeSheet clock components from text', () => {
	it.each([
		['HOUR("15:45")', 15],
		['MINUTE("13:45:24")', 45],
		['SECOND("13:45:32")', 32],
		['HOUR("00:00:00")', 0],
		['SECOND("23:59:59")', 59],
		['MINUTE(RIGHT("time 6:07",4))', 7],
		['HOUR("7:30 PM")', 19],
		['MINUTE("7:30 AM")', 30],
		['SECOND("7:30:42 PM")', 42],
		['HOUR("12:00 AM")', 0],
		['HOUR("12:00 PM")', 12],
		['HOUR("7 p")', 19],
		['MINUTE("7PM")', 0],
		['HOUR(" 7 : 3 pM ")', 19],
		['SECOND("7:30:4 pm")', 4],
	] as const)('%s returns %s', (formula, expected) => {
		expect(run(formula)).toEqual({ value: expected, unit: 'scalar' });
		expect(analyzeVisioFormula(formula).unsupportedFunctions).toEqual([]);
	});

	it('retains locale-dependent cases and rejects out-of-range components', () => {
		expect(number('IFERROR(HOUR("24:00"),-1)')).toBe(-1);
		expect(number('IFERROR(MINUTE("12:60"),-1)')).toBe(-1);
		expect(number('IFERROR(SECOND("12:00:60"),-1)')).toBe(-1);
		expect(number('IFERROR(HOUR("6"),-1)')).toBe(-1);
		expect(number('IFERROR(HOUR("7:66 PM"),-1)')).toBe(-1);
		expect(() => run('HOUR("7:30 A.M.")')).toThrow(/locale/);
	});
});

describe('TIME', () => {
	// Native Visio 16 ShapeSheet ResultU, via record-visio-formula-functions.ps1.
	it.each([
		['TIME(15,30,30)', 55830],
		['TIME(25,0,0)', 3600],
		['TIME(0,60,61)', 3661],
		['TIME(23,59,59.5)', 86399],
		['TIME(1.5,1.5,1.5)', 3661],
		['TIME(24,0,0)', 0],
		['TIME(-1,0,0)', 54000],
		['TIME(1,-1,0)', 47700],
		['TIME(0,0,-1.5)', 65535],
		['TIME(0,0,-0.5)', 0],
		['TIME(65535,65535,65535)', 77235],
		['TIME(65536,65536,65537)', 1],
		['TIME(0,0,2147483647.5)', 65535],
		['TIME(0,0,-2147483647.5)', 1],
		['TIME(0,0,2147483648)', 0],
		['TIME(0,0,-2147483649)', 0],
	] as const)('%s returns %s seconds since midnight', (formula, seconds) => {
		expect(run(formula)).toEqual({ value: seconds / 86400, unit: 'time' });
		expect(analyzeVisioFormula(formula).unsupportedFunctions).toEqual([]);
	});

	it('composes with clock components and refuses unverified coercions', () => {
		expect(number('HOUR(TIME(25,0,0))')).toBe(1);
		expect(number('SECOND(TIME(0,0,61))')).toBe(1);
		expect(() => run('TIME(1,2)')).toThrow(/argument count/);
		expect(() => run('TIME(1 in,0,0)')).toThrow(/plain numbers/);
		expect(() => run('TIME("2",0,0)')).toThrow(/text arguments/);
	});
});

describe('ANGLETOLOC and LOCTOPAR', () => {
	it('converts an angle and a point between parent and local frames', () => {
		const angle = run('ANGLETOLOC(SHEETREF(),180 deg)');
		expect(angle.unit).toBe('angle');
		expect(angle.value).toBeCloseTo(Math.PI / 2, 12);
		// Local (2,1) is one inch right of the pin; a quarter turn puts it one inch above it.
		expect(run('PNTX(LOCTOPAR(SHEETREF(),2,1))').value).toBeCloseTo(5, 12);
		expect(run('PNTY(LOCTOPAR(SHEETREF(),2,1))').value).toBeCloseTo(5, 12);
		expect(run('PNTX(LOCTOPAR(SHEETREF(),1,2))').value).toBeCloseTo(4, 12);
	});
	it('refuses other sheets, flips and misuse', () => {
		expect(() => run('ANGLETOLOC(1,0)')).toThrow(/sheet other than/);
		expect(() => run('LOCTOPAR(SHEETREF(),1,1)')).toThrow(/does not return a number/);
		expect(() => run('PNTX(LOCTOPAR(SHEETREF(),1))')).toThrow(/argument count/);
		expect(() => run('ANGLETOLOC(SHEETREF(),1 in)')).toThrow(/angle/);
		const flipped = (reference: { cell: string }) =>
			reference.cell === 'FlipX' ? { value: 1, unit: 'scalar' as const } : resolve(reference);
		expect(() => run('ANGLETOLOC(SHEETREF(),0)', flipped)).toThrow(/flipped/);
	});
	it('records the frame cells as dependencies', () => {
		const cellsOf = (source: string) =>
			analyzeVisioFormula(source).references.map((reference) => reference.cell);
		expect(cellsOf('ANGLETOLOC(SHEETREF(),0)')).toEqual(['Angle', 'FlipX', 'FlipY']);
		expect(cellsOf('PNTX(LOCTOPAR(SHEETREF(),Width,1))')).toEqual(
			expect.arrayContaining(['PinX', 'PinY', 'LocPinX', 'LocPinY', 'Angle', 'Width']),
		);
		expect(analyzeVisioFormula('ANGLETOLOC(SHEETREF(),0)').unsupportedFunctions).toEqual([]);
	});
});

describe('INDIRECT', () => {
	it('reads the cell a text address names', () => {
		expect(number('INDIRECT("User.Target")')).toBe(7);
		expect(number('INDIRECT("User."&"Name")*2')).toBe(14);
		expect(
			run('INDIRECT("Sheet.2!Width")', (ref) =>
				resolve({ cell: ref.shapeId === '2' ? 'Width' : 'x' }),
			).unit,
		).toBe('length');
	});
	it('fails on an address that is not a cell', () => {
		expect(() => run('INDIRECT("1+")')).toThrow();
		expect(() => run('INDIRECT("Width+1")')).toThrow(/cell address/);
		expect(() => run('INDIRECT("Missing")')).toThrow(/Unknown cell/);
		expect(() => run('INDIRECT()')).toThrow(/argument count/);
	});
	it('is static for a literal address only when asked, and dynamic for a computed one', () => {
		const literal = analyzeVisioFormula('INDIRECT("User.Target")', { literalIndirect: true });
		expect(literal).toMatchObject({ dynamic: false, unsupportedFunctions: [] });
		expect(literal.references).toEqual([{ cell: 'User.Target' }]);
		expect(
			analyzeVisioFormula('INDIRECT("Sheet.3!Width")', { literalIndirect: true }).references,
		).toEqual([{ shapeId: '3', cell: 'Width' }]);
		expect(analyzeVisioFormula('INDIRECT("User.Target")').dynamic).toBe(true);
		expect(analyzeVisioFormula('INDIRECT("User."&"Name")', { literalIndirect: true }).dynamic).toBe(
			true,
		);
		expect(analyzeVisioFormula('INDIRECT(Width)').dynamic).toBe(true);
		expect(analyzeVisioFormula('INDIRECT("1+")').dynamic).toBe(true);
	});
});

describe('TIMEVALUE', () => {
	it.each([
		['TIMEVALUE(45000.875)', 75600],
		['TIMEVALUE(45000.875,)', 75600],
		['TIMEVALUE("07:30",)', 27000],
		['TIMEVALUE(TIME(3,21,13))', 12073],
		['TIMEVALUE("14:30")', 52200],
		['TIMEVALUE(" 8 : 3 : 2 ")', 28982],
		['TIMEVALUE("7 p")', 68400],
		['TIMEVALUE("12:00 AM")', 0],
		['TIMEVALUE("12:00 PM")', 43200],
		['TIMEVALUE("7:30"&" PM")', 70200],
	])('returns native time %s corresponding to %i seconds', (formula, seconds) => {
		expect(run(formula)).toEqual({ value: seconds / 86400, unit: 'time' });
	});

	it.each(['""', '"14"', '"24:00"', '"2:72"', '"2:15:60"'])(
		'reports a native value error for %s',
		(argument) => {
			expect(() => run(`TIMEVALUE(${argument})`)).toThrow(
				expect.objectContaining({ code: 'value' }),
			);
			expect(number(`IFERROR(HOUR(TIMEVALUE(${argument})),-99)`)).toBe(-99);
		},
	);

	it.each([
		['2026-06-06 12:15:30', 0.510763888887595],
		['2026-6-6 4:5', 0.170138888890506],
		['2024-02-29 23:59:59', 0.99998842592322],
		['2026-06-06', 0],
		['8900-01-01 23:59:59', 0.999988425988704],
	])('discards the native calendar part of %s', (text, value) => {
		const result = run(`TIMEVALUE("${text}")`);
		expect(result.unit).toBe('time');
		expect(result.value).toBeCloseTo(value, 13);
	});

	it.each(['2025-02-29 12:15:30', '2026-06-06 24:00:00', '8900-01-02 12:15:30'])(
		'returns the native value error for invalid date-and-clock text %s',
		(text) => {
			expect(number(`IFERROR(TIMEVALUE("${text}"),-99)`)).toBe(-99);
		},
	);

	it('retains the live fraction before rounding clock fields or a saved cache', () => {
		expect(run('TIMEVALUE(0.6337)')).toEqual({ value: 0.6337, unit: 'time' });
		expect(number('SECOND(TIMEVALUE(0.6337))')).toBe(32);
		expect(run('TIMEVALUE(0.00000679)')).toEqual({ value: 0.00000679, unit: 'time' });
		expect(number('SECOND(TIMEVALUE(0.00000679))')).toBe(1);
		expect(run('TIMEVALUE(DATE(2026,12,9)+TIME(3,21,13))')).toEqual({
			value: 0.13973379629896954,
			unit: 'time',
		});
	});

	it.each(['"2020-01-01T13:15"', '"07:30",""', ',', '2 in', '-0.5', '1.9999996'])(
		'leaves unverified conversion %s unsupported rather than using an IFERROR fallback',
		(argument) => {
			expect(() => run(`IFERROR(HOUR(TIMEVALUE(${argument})),-99)`)).toThrow(
				expect.objectContaining({ code: 'unsupported' }),
			);
		},
	);
});

describe('clock parts from year-first calendar text', () => {
	it.each([
		['HOUR("2026-06-06 19:15:30")', 19],
		['MINUTE("2026-06-06 19:15:30")', 15],
		['SECOND("2026-06-06 19:15:30")', 30],
		['HOUR("2026-06-06")', 0],
		['HOUR("2026-06-06 19:15")', 19],
		['HOUR("2026-06-06 "&"19:15:30")', 19],
	] as const)('%s returns the native clock component', (formula, value) => {
		expect(number(formula)).toBe(value);
	});
});

describe('ShapeSheet DATE numeric components', () => {
	it.each([
		['DATE(2024.9,2,29)', 45351],
		['DATE(2024,2.9,29.9)', 45351],
		['DATE(2024,2,0)', 45322],
		['DATE(2024,2,30)', 45352],
		['DATE(2024,13,1)', 45658],
		['DATE(2024,0,1)', 45261],
		['DATE(2024,-1.9,1)', 45231],
		['DATE(2024,2,-1.9)', 45321],
		['DATE(2024,2,90)', 45412],
		['DATE(5500,-32768,1)', 317488],
		['DATE(5500,32767,32767)', 2344934],
		['YEAR(DATE(2024,13,1))', 2025],
		['DAY(DATE(2023,2,29))', 1],
	] as const)('%s matches Visio numeric calendar arithmetic', (formula, expected) => {
		expect(number(formula)).toBe(expected);
	});
	it('does not normalize invalid text dates or assume wraparound outside the numeric subset', () => {
		expect(number('IFERROR(YEAR("2024-02-30"),-1)')).toBe(-1);
		expect(() => run('DATE(2024,2,-32768)')).toThrow(/DATE/);
		expect(() => run('DATE(9999,13,1)')).toThrow(/DATE/);
		expect(() => run('DATE(2024,65538,65565)')).toThrow(/DATE/);
	});
});

describe('ShapeSheet year-first dates with known explicit locale IDs', () => {
	it.each([0, 1031, 1033, 1041, 1043, 2057, 3081])(
		'accepts native year-first date and time forms with LCID %s',
		(lcid) => {
			expect(number(`DAY("2024-02-29",${lcid})`)).toBe(29);
			expect(number(`HOUR("2024-02-29 14:30:15",${lcid})`)).toBe(14);
			expect(number(`SECOND(" 2024-02-29T14:30:15 ",${lcid})`)).toBe(15);
			expect(number(`TIMEVALUE("2024-02-29",${lcid})`)).toBe(0);
			expect(number(`WEEKDAY("2024-02-29",${lcid})`)).toBe(4);
		},
	);
	it.each([
		'HOUR("2024-02-29T14:30",1031)',
		'HOUR("2024-02-29t14:30:15",1031)',
		'DAY("2023-02-29",1031)',
		'YEAR("8900-01-02",1031)',
		'DAY("2024-02-29",99999)',
	])('%s stays outside support', (formula) => {
		expect(() => run(formula)).toThrow(/locale/);
	});
});

describe('ShapeSheet year-first meridiem dates with known explicit locale IDs', () => {
	it.each([0, 1031, 1033, 1041, 1043, 2057, 3081])(
		'preserves the native calendar and clock with LCID %s',
		(lcid) => {
			const text = '"2024-02-29 2:30:15 PM"';
			expect(number('HOUR("2024-02-29 0:30 AM",' + lcid + ')')).toBe(0);
			expect(number('HOUR("2024-02-29 14:30 AM",' + lcid + ')')).toBe(14);
			expect(number('IFERROR(HOUR("2024-02-29 24:30 AM",' + lcid + '),-1)')).toBe(-1);
			expect(number(`DAY(${text},${lcid})`)).toBe(29);
			expect(number(`DAYOFYEAR(${text},${lcid})`)).toBe(60);
			expect(number(`WEEKDAY(${text},${lcid})`)).toBe(4);
			expect(number(`DATEVALUE(${text},${lcid})`)).toBe(45351);
			expect(number(`DATETIME(${text},${lcid})`)).toBeCloseTo(45351 + 52215 / 86400, 9);
			expect(number(`TIMEVALUE(${text},${lcid})`)).toBeCloseTo(52215 / 86400, 10);
			expect(number(`HOUR(${text},${lcid})`)).toBe(14);
			expect(number(`MINUTE(${text},${lcid})`)).toBe(30);
			expect(number(`SECOND(${text},${lcid})`)).toBe(15);
			expect(number(`HOUR("2024-02-29 12:30:15 AM",${lcid})`)).toBe(0);
			expect(number(`HOUR("2024-02-29 2 PM",${lcid})`)).toBe(14);
			expect(number(`HOUR("2024-2-9 02:30 pm",${lcid})`)).toBe(14);
		},
	);
	it.each(['HOUR("2024-02-29 2:30 PM",99999)', 'HOUR("02/29/2024 2:30 PM",1033)'])(
		'does not infer support for %s',
		(formula) => {
			expect(() => run(formula)).toThrow(/locale|meridiem/);
		},
	);
});

describe('ShapeSheet fixed-width ISO dates with known explicit locale IDs', () => {
	it.each([
		['DATETIME("2024-02-29T14:30:15",1033)', 45351 + 52215 / 86400],
		['DATEVALUE("2024-02-29T14:30:15",1031)', 45351],
		['TIMEVALUE("2024-02-29T14:30:15",2057)', 52215 / 86400],
		['YEAR("2024-02-29T14:30:15",3081)', 2024],
		['MONTH("2024-02-29T14:30:15",1043)', 2],
		['DAY("2024-02-29T14:30:15",1041)', 29],
		['DAYOFYEAR("2024-02-29T14:30:15",0)', 60],
		['HOUR("2024-02-29T14:30:15",1033)', 14],
		['MINUTE("2024-02-29T14:30:15",1031)', 30],
		['SECOND("2024-02-29T14:30:15",2057)', 15],
		['WEEKDAY("2024-02-29T14:30:15",3081)', 4],
	] as const)('%s matches desktop Visio', (formula, expected) => {
		expect(number(formula)).toBeCloseTo(expected, 9);
	});
	it.each([
		'DAY("2024-02-29T14:30:15",99999)',
		'DAY("2024-02-29T14:30:15",1033 in)',
		'DAY("2024-02-29T14:30:15","1033")',
		'DAY("2024-02-29T14:30:15",1032+1)',
		'DAY("2024-02-29T14:30:15Z",1033)',
		'DAY("2023-02-29T14:30:15",1033)',
		'DAY("02/03/2024",1033)',
		'DAY("02/03/2024",2057)',
	])('%s does not infer a locale conversion', (formula) => {
		expect(() => run(formula)).toThrow(/locale/);
	});
});

describe('ShapeSheet ISO fractional seconds', () => {
	it.each(['', ',0', ',1031', ',1033', ',1041', ',1043', ',2057', ',3081'])(
		'discards only the bounded fraction before date and clock calculations (%s)',
		(locale) => {
			expect(number(`SECOND("2024-02-29T23:59:59.999"${locale})`)).toBe(59);
			expect(number(`DAY("2024-02-29T23:59:59.9999"${locale})`)).toBe(29);
			expect(number(`TIMEVALUE("2024-02-29T14:30:15.1"${locale})`)).toBeCloseTo(52215 / 86400, 10);
			expect(number(`DATETIME("2024-02-29T14:30:15.1234"${locale})`)).toBeCloseTo(
				45351 + 52215 / 86400,
				9,
			);
		},
	);

	it.each([
		'2024-02-29 14:30:15.123',
		'2024-02-29T14:30:15.',
		'2024-02-29T14:30:15.12345',
		'2024-02-29T14:30:15.1Z',
		'2024-02-29T14:30:15.1+02:00',
		'2023-02-29T14:30:15.1',
		'2024-02-29T14:30:60.1',
	])('does not extend recognition to unverified or invalid variants: %s', (value) => {
		expect(() => run(`SECOND("${value}",1031)`)).toThrow(/locale/);
	});
});

describe('ShapeSheet year-first dates with AM or PM', () => {
	it.each([
		['2026-12-11 1:24:05 PM', 46367, 2026, 5, 13, 24, 5],
		['2026-12-11 01:24:05 PM', 46367, 2026, 5, 13, 24, 5],
		['2026-12-11 12:00 AM', 46367, 2026, 5, 0, 0, 0],
		['2026-12-11 12:00 PM', 46367, 2026, 5, 12, 0, 0],
		['2026-12-11 7:30 pm', 46367, 2026, 5, 19, 30, 0],
		['2026-12-11  7:30 PM ', 46367, 2026, 5, 19, 30, 0],
		['2026-12-11 7:30PM', 46367, 2026, 5, 19, 30, 0],
		['2026-12-11 7:3 PM', 46367, 2026, 5, 19, 3, 0],
		['2026-12-11 7 PM', 46367, 2026, 5, 19, 0, 0],
		['2024-02-29 11:59:59 PM', 45351, 2024, 4, 23, 59, 59],
		['2026-12-11 0:23:45 AM', 46367, 2026, 5, 0, 23, 45],
		['2026-12-11 00:24 PM', 46367, 2026, 5, 12, 24, 0],
		['2026-12-11 13:24 PM', 46367, 2026, 5, 13, 24, 0],
		['2026-12-11 19:23:45 AM', 46367, 2026, 5, 19, 23, 45],
		['2026-12-11 23:23:45 PM', 46367, 2026, 5, 23, 23, 45],
	])('matches native Visio for %s', (text, day, year, weekday, hour, minute, second) => {
		const fraction = (hour * 3600 + minute * 60 + second) / 86400;
		expect(number(`DATETIME("${text}")`)).toBeCloseTo(day + fraction, 8);
		expect(number(`DATEVALUE("${text}")`)).toBe(day);
		expect(number(`TIMEVALUE("${text}")`)).toBeCloseTo(fraction, 8);
		expect(number(`WEEKDAY("${text}")`)).toBe(weekday);
		expect(number(`YEAR("${text}")`)).toBe(year);
		expect(number(`HOUR("${text}")`)).toBe(hour);
		expect(number(`MINUTE("${text}")`)).toBe(minute);
		expect(number(`SECOND("${text}")`)).toBe(second);
	});

	it.each(['2026-12-11 7:60 PM', '2026-12-11 7:30:60 PM', '2023-02-29 11:59:59 PM'])(
		'retains the native value error for %s',
		(text) => {
			expect(number(`IFERROR(HOUR("${text}"),-1)`)).toBe(-1);
		},
	);

	it.each(['2026-12-11T07:30:00 PM', '2026-12-11 7:30 A.M.', '2026/12/11 7:30 PM'])(
		'does not broaden the supported spelling to %s',
		(text) => {
			expect(() => run(`HOUR("${text}")`)).toThrow(
				/locale-dependent (?:date|clock) text|nonstandard meridiem hour/u,
			);
		},
	);
});

describe('ShapeSheet clock-only text with a mixed 24-hour value and AM/PM', () => {
	it.each([
		['0:23:45 AM', 0],
		['0:23:45 PM', 12],
		['13:23:45 PM', 13],
		['19:23:45 AM', 19],
		['23:23:45 PM', 23],
	])('matches the native clock for %s', (text, hour) => {
		expect(number('TIMEVALUE("' + text + '")')).toBeCloseTo((hour * 3600 + 1425) / 86400, 9);
		expect(number('HOUR("' + text + '")')).toBe(hour);
		expect(number('MINUTE("' + text + '")')).toBe(23);
		expect(number('SECOND("' + text + '")')).toBe(45);
	});

	it.each(['24:23:45 AM', '25:23:45 PM', '99:23:45 PM'])(
		'returns the native value error for %s',
		(clock) => {
			for (const func of ['TIMEVALUE', 'HOUR', 'MINUTE', 'SECOND']) {
				expect(number('IFERROR(' + func + '("' + clock + '"),-1)')).toBe(-1);
			}
			for (const func of ['DATETIME', 'DATEVALUE', 'TIMEVALUE', 'HOUR', 'WEEKDAY']) {
				expect(number('IFERROR(' + func + '("2026-12-11 ' + clock + '"),-1)')).toBe(-1);
			}
		},
	);
});

describe('ShapeSheet clock-only text with known explicit locale IDs', () => {
	it.each([0, 1031, 1033, 1041, 1043, 2057, 3081])('matches Visio 16 for LCID %s', (lcid) => {
		const clocks = [
			['14:30:15', 14, 30, 15],
			['7:05', 7, 5, 0],
			['07:30', 7, 30, 0],
			['00 AM', 0, 0, 0],
			['0:23:45 PM', 12, 23, 45],
			['19:23:45 AM', 19, 23, 45],
			['7:30 PM', 19, 30, 0],
			['23:59:59', 23, 59, 59],
			['7 p', 19, 0, 0],
		] as const;
		for (const [clock, hour, minute, second] of clocks) {
			const args = '"' + clock + '",' + lcid;
			const fraction = (hour * 3600 + minute * 60 + second) / 86400;
			expect(number('TIMEVALUE(' + args + ')')).toBeCloseTo(fraction, 10);
			expect(number('HOUR(' + args + ')')).toBe(hour);
			expect(number('MINUTE(' + args + ')')).toBe(minute);
			expect(number('SECOND(' + args + ')')).toBe(second);
		}
		for (const clock of ['24:00:00', '7:60', '7']) {
			for (const name of ['TIMEVALUE', 'HOUR', 'MINUTE', 'SECOND']) {
				expect(number('IFERROR(' + name + '("' + clock + '",' + lcid + '),-1)')).toBe(-1);
			}
		}
	});

	it('does not guess an unverified locale or alternate clock syntax', () => {
		expect(() => run('TIMEVALUE("7:30",99999)')).toThrow(/locale/);
		expect(() => run('TIMEVALUE("7:30 A.M.",1033)')).toThrow(/locale/);
	});
});

describe('ShapeSheet calendar functions with standalone clock text', () => {
	it.each(['', ',0', ',1031', ',1033', ',1041', ',1043', ',2057', ',3081'])(
		'matches the native base date and retains the fractional clock (locale %s)',
		(locale) => {
			const clocks = [
				['07:30:15', 7 * 3600 + 30 * 60 + 15],
				['12:15:30', 12 * 3600 + 15 * 60 + 30],
				['7:5', 7 * 3600 + 5 * 60],
				['7 PM', 19 * 3600],
				['0:23 PM', 12 * 3600 + 23 * 60],
				['19:23 AM', 19 * 3600 + 23 * 60],
				['23:59:59', 86399],
			] as const;
			for (const [clock, seconds] of clocks) {
				const args = '"' + clock + '"' + locale;
				expect(run('DATETIME(' + args + ')')).toEqual({ value: seconds / 86400, unit: 'time' });
				expect(run('DATEVALUE(' + args + ')')).toEqual({ value: 0, unit: 'time' });
				for (const [name, value] of [
					['YEAR', 1899],
					['MONTH', 12],
					['DAY', 30],
					['DAYOFYEAR', 364],
					['WEEKDAY', 6],
				]) {
					expect(number(name + '(' + args + ')')).toBe(value);
				}
			}
			for (const invalid of ['24:00:00', '7:60', '7']) {
				for (const name of [
					'DATETIME',
					'DATEVALUE',
					'YEAR',
					'MONTH',
					'DAY',
					'DAYOFYEAR',
					'WEEKDAY',
				]) {
					expect(number('IFERROR(' + name + '("' + invalid + '"' + locale + '),-1)')).toBe(-1);
				}
			}
		},
	);

	it('retains unsupported localized punctuation and unknown locale IDs', () => {
		expect(() => run('DATETIME("07:30:15",99999)')).toThrow(/locale/);
		expect(() => run('YEAR("7:30 A.M.",1033)')).toThrow(/locale/);
	});
});
