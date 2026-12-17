import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx } from './edit';
import { cell, fixture, rectangle, section, shape } from './test-fixtures';
import { analyzeVisioFormula, evaluateVisioFormula, type VisioFormulaValue } from './formula';

// Expected values were recorded from Visio 16 (scripts/office/visio/record-visio-formula-functions.ps1).
const resolve = (reference: { cell: string }): VisioFormulaValue => {
	if (reference.cell === 'Width') return { value: 3, unit: 'length' };
	if (reference.cell === 'TRUE' || reference.cell === 'FALSE')
		return { value: Number(reference.cell === 'TRUE'), unit: 'scalar' };
	if (reference.cell === 'Name') throw new Error('not numeric');
	throw new Error(`Unknown cell ${reference.cell}`);
};
const run = (source: string) => evaluateVisioFormula(source, resolve);
const number = (source: string) => run(source).value;

describe('ShapeSheet string functions on literal text', () => {
	it('measures and searches text', () => {
		expect(number('LEN("hello")')).toBe(5);
		expect(number('FIND("l","hello")')).toBe(3);
		expect(number('FIND("l","hello",4)')).toBe(4);
		expect(number('FIND("","hello")')).toBe(1);
		expect(() => run('FIND("z","hello")')).toThrow(/did not find/);
		expect(() => run('FIND("L","hello")')).toThrow(/did not find/);
		expect(() => run('FIND("l","hello",0)')).toThrow(/outside/);
		expect(() => run('FIND("l","hello",6)')).toThrow(/outside/);
	});

	it.each([
		['FIND("L","hello",,TRUE)', 3],
		['FIND("l","hello",4,)', 4],
		['FIND("l","hello",,)', 3],
		['FIND("l","hello",)', 3],
		['FIND("","hello",,TRUE)', 1],
		['IFERROR(FIND("L","hello",,),77)', 77],
		['FIND("L","hello",1,TRUE)', 3],
		['FIND("L","hello",4,TRUE)', 4],
		['IFERROR(FIND("L","hello",1,FALSE),77)', 77],
		['FIND("L","hello",1,-1)', 3],
		['FIND("L","hello",1,0.2)', 3],
		['FIND("L","hello",1," true ")', 3],
		['FIND("l","hello",1,"FALSE")', 3],
		['FIND("L","hello",1,"1e2")', 3],
		['IFERROR(FIND("l","hello",1,""),77)', 77],
		['FIND("a","ABC",4294967297,1)', 1],
		['FIND("","")', 1],
		['FIND("","abc",5)', 4],
		['FIND("","abc",-1)', 4],
		['IFERROR(FIND("","abc",0),77)', 77],
		['IFERROR(FIND("*","ABC",1,TRUE),77)', 77],
	])('matches native Visio FIND for %s', (formula, expected) => {
		expect(number(formula)).toBe(expected);
	});

	it('does not guess locale-dependent case conversion in FIND', () => {
		expect(() => run('FIND("i","İ",1,TRUE)')).toThrow(/locale-dependent/);
	});

	it('compares text with STRSAME and finds list items with LOOKUP', () => {
		expect(number('STRSAME("a","a")')).toBe(1);
		expect(number('STRSAME("abc","ABC")')).toBe(0);
		expect(number('STRSAME("abc","ABC",1)')).toBe(1);
		expect(number('STRSAME("a","b",2)')).toBe(0);
		expect(number('LOOKUP("b","a;b;c")')).toBe(1);
		expect(number('LOOKUP("B","a;b;c")')).toBe(1);
		expect(number('LOOKUP("z","a;b;c")')).toBe(-1);
		expect(number('LOOKUP("b","a;;b")')).toBe(2);
		expect(number('LOOKUP("","a;;b")')).toBe(1);
	});

	it('takes parts of text', () => {
		expect(number('LEN(MID("hello",2,3))')).toBe(3);
		expect(number('LEN(MID("hello",4,100))')).toBe(2);
		expect(number('LEN(MID("hello",9,1))')).toBe(0);
		expect(number('LEN(MID("hello",2,-1))')).toBe(4);
		expect(() => run('LEN(MID("hello",0,3))')).toThrow(/at least 1/);
		expect(number('LEN(LEFT("hello",2))')).toBe(2);
		expect(number('LEN(LEFT("hello"))')).toBe(1);
		expect(number('LEN(LEFT("hello",0))')).toBe(0);
		expect(number('LEN(LEFT("hello",-1))')).toBe(5);
		expect(number('LEN(RIGHT("hello",9))')).toBe(5);
		expect(number('LEN(RIGHT("hello"))')).toBe(1);
		expect(number('FIND("l",MID("hello",4,2))')).toBe(1);
	});

	it.each([
		['STRSAME(LEFT("ABCDE",2.9),"AB")', 1],
		['STRSAME(RIGHT("ABCDE",2.9),"DE")', 1],
		['LEN(LEFT("ABCDE",0.9))', 0],
		['LEN(RIGHT("ABCDE",-0.9))', 0],
		['LEN(LEFT("ABCDE",-1.9))', 5],
		['LEN(RIGHT("ABCDE",-1))', 5],
		['LEN(RIGHT("ABCDE",-1.9))', 5],
	])('matches native Visio text extraction for %s', (formula, expected) => {
		expect(number(formula)).toBe(expected);
	});

	it.each([
		['LEN(MID("ABCDE",-1,2))', 0],
		['LEN(MID("ABCDE",-1.9,-1))', 0],
		['IFERROR(LEN(MID("ABCDE",-0.9,2)),99)', 99],
		['STRSAME(MID("ABCDE",1.9,2.9),"AB")', 1],
		['STRSAME(MID("ABCDE",4294967297,2),"AB")', 1],
		['STRSAME(MID("ABCDE",1,4294967297),"A")', 1],
		['STRSAME(MID("ABCDE",1,-4294967295),"A")', 1],
		['LEN(MID("ABCDE",3,2147483648))', 3],
		['LEN(MID("ABCDE",3,-0.9))', 0],
	])('matches native Visio MID scalar indexes for %s', (formula, expected) => {
		expect(number(formula)).toBe(expected);
	});

	it('changes text', () => {
		expect(number('LEN(UPPER("ab")&"cd")')).toBe(4);
		expect(number('LEN(LOWER("ABC"))')).toBe(3);
		expect(number('LEN(TRIM("  a  b "))')).toBe(3);
		expect(number('LEN(SUBSTITUTE("aXbX","X","yy"))')).toBe(6);
		expect(number('LEN(SUBSTITUTE("aaa","a","bb",2))')).toBe(4);
		expect(number('LEN(SUBSTITUTE("aaa","","b"))')).toBe(3);
		expect(number('LEN(REPLACE("hello",2,2,"ZZZZ"))')).toBe(7);
		expect(number('LEN(REPLACE("hello",4,10,"Z"))')).toBe(4);
		expect(() => run('LEN(REPLACE("hello",0,2,"Z"))')).toThrow(/at least 1/);
		expect(number('LEN(CHAR(65))')).toBe(1);
		expect(number('FIND("A",CHAR(65))')).toBe(1);
		expect(() => run('LEN(CHAR(0))')).toThrow(/1 to 255/);
		expect(() => run('LEN(CHAR(300))')).toThrow(/1 to 255/);
	});

	it('removes edge whitespace and keeps the first code unit of each interior run in TRIM', () => {
		// Desktop Visio 16.0.20625 classified these code points as whitespace.
		const codes = [
			9, 10, 11, 12, 13, 32, 133, 160, 5760, 6158, 8192, 8193, 8194, 8195, 8196, 8197, 8198, 8199,
			8200, 8201, 8202, 8232, 8233, 8239, 8287, 12288,
		];
		for (const code of codes) {
			const char = `UNICHAR(${code})`;
			const source = `${char}&" "&"a"&${char}&" "&CHAR(9)&"b"&${char}`;
			expect(number(`STRSAME(TRIM(${source}),"a"&${char}&"b")`), char).toBe(1);
			expect(number(`LEN(TRIM(${char}&" "&CHAR(9)))`), char).toBe(0);
		}
	});

	it('preserves zero-width formatting characters and follows the order of mixed whitespace in TRIM', () => {
		for (const code of [8203, 8204, 8205, 8288, 65279]) {
			const char = `UNICHAR(${code})`;
			expect(number(`STRSAME(TRIM(" "&${char}&UNICHAR(160)),${char})`), char).toBe(1);
		}
		expect(number('STRSAME(TRIM("a"&CHAR(13)&CHAR(10)&"b"),"a"&CHAR(13)&"b")')).toBe(1);
		expect(number('STRSAME(TRIM("a"&CHAR(10)&CHAR(13)&"b"),"a"&CHAR(10)&"b")')).toBe(1);
		expect(number('STRSAME(TRIM("a "&CHAR(9)&"b"),"a b")')).toBe(1);
		expect(number('STRSAME(TRIM("  a   b  "),"a b")')).toBe(1);
	});

	it.each([
		['LEN(REPT("abc",0))', 0],
		['LEN(REPT("abc",0.9))', 0],
		['LEN(REPT("abc",2.75))', 6],
		['LEN(REPT("",5))', 0],
		['STRSAME(REPT("ab",2.9),"abab")', 1],
		['STRSAME(REPT("😀",2),"😀😀")', 1],
		['STRSAME(REPT(TRIM(" a  b "),2),"a ba b")', 1],
		['STRSAME(REPT(REPT("ab",2),3),"abababababab")', 1],
		['STRSAME(LEFT(REPT("ab",3),3),"aba")', 1],
		['LEN(REPT("z"," 2.9 "))', 2],
		['LEN(REPT("z","0x3"))', 3],
		['LEN(REPT("z","2e1"))', 20],
		['LEN(REPT("z","TRUE"))', 1],
		['LEN(REPT("z","FALSE"))', 0],
	])('matches native Visio REPT for %s', (formula, expected) => {
		expect(number(formula)).toBe(expected);
	});

	it('keeps unsupported REPT counts and repeated-text limits out of IFERROR', () => {
		for (const count of ['-1', '2 cm', '"a"']) {
			expect(() => run(`IFERROR(LEN(REPT("a",${count})),77)`)).toThrow(
				expect.objectContaining({ code: 'unsupported' }),
			);
		}
		expect(() => run('IFERROR(LEN(REPT("ab",4097)),77)')).toThrow(
			expect.objectContaining({ code: 'limit' }),
		);
		expect(() => run('LEN(REPT("ab",2100)&REPT("ab",2100))')).toThrow(
			expect.objectContaining({ code: 'limit' }),
		);
	});

	it('matches all Windows-1252 high bytes recorded from desktop Visio CHAR', () => {
		const points = [
			8364, 129, 8218, 402, 8222, 8230, 8224, 8225, 710, 8240, 352, 8249, 338, 141, 381, 143, 144,
			8216, 8217, 8220, 8221, 8226, 8211, 8212, 732, 8482, 353, 8250, 339, 157, 382, 376,
		];
		for (const [i, point] of points.entries()) {
			const code = 128 + i;
			expect(
				number(`STRSAME(CHAR(${code}),"${String.fromCharCode(point)}")`),
				`CHAR(${code})`,
			).toBe(1);
		}
	});

	it('keeps CHAR scalar truncation and range errors', () => {
		expect(number('STRSAME(CHAR(128.1),"€")')).toBe(1);
		expect(number('STRSAME(CHAR(255.9),"ÿ")')).toBe(1);
		expect(number('IFERROR(LEN(CHAR(0.9)),77)')).toBe(77);
		expect(number('IFERROR(LEN(CHAR(256)),77)')).toBe(77);
		expect(number('IFERROR(LEN(CHAR(4294967424)),77)')).toBe(77);
	});

	it.each([
		['STRSAME(UNICHAR(65.9),"A")', 1],
		['STRSAME(UNICHAR(937),"\u03a9")', 1],
		['STRSAME(UNICHAR(19968),"\u4e00")', 1],
		['STRSAME(UNICHAR(128),CHAR(128))', 0],
		['FIND(UNICHAR(8364),"A"&CHAR(128)&"B")', 2],
		['LEN(UNICHAR(9))', 1],
		['STRSAME(UNICHAR(65536+65),"A")', 1],
		['STRSAME(UNICHAR(-65471.9),"A")', 1],
		['STRSAME(UNICHAR(128512),UNICHAR(62976))', 1],
		['STRSAME(UNICHAR(2147483647.99),UNICHAR(65535))', 1],
		['STRSAME(UNICHAR(-2147483647.99),UNICHAR(1))', 1],
		['LEN(UNICHAR(55357))', 1],
		['STRSAME(UNICHAR(55357)&UNICHAR(56832),"\u{1f600}")', 1],
		['LEN(UNICHAR(55357)&UNICHAR(56832))', 2],
		['IFERROR(LEN(UNICHAR(-0.9)),77)', 77],
		['IFERROR(LEN(UNICHAR(65536)),77)', 77],
		['IFERROR(LEN(UNICHAR(2147483648)),77)', 77],
		['IFERROR(LEN(UNICHAR(-2147483649)),77)', 77],
		['IFERROR(LEN(UNICHAR(4294967297)),77)', 77],
	])('matches native scalar ShapeSheet UNICHAR for %s', (formula, expected) => {
		expect(number(formula)).toBe(expected);
	});

	it.each([
		['STRSAME(UNICHAR("65"),"A")', 1],
		['STRSAME(UNICHAR(" +065.99 "),"A")', 1],
		['STRSAME(UNICHAR("6.5e1"),"A")', 1],
		['STRSAME(UNICHAR("65."),"A")', 1],
		['STRSAME(UNICHAR(" -65471.9 "),"A")', 1],
		['STRSAME(UNICHAR(" TrUe "),UNICHAR(1))', 1],
		['STRSAME(UNICHAR("0X41"),"A")', 1],
		['STRSAME(UNICHAR("+0x10041"),"A")', 1],
		['STRSAME(UNICHAR("-0x41"),UNICHAR(65471))', 1],
		['STRSAME(UNICHAR("6"&INT(5)),"A")', 1],
		['STRSAME(UNICHAR(TRIM(" 65 ")),"A")', 1],
		['STRSAME(UNICHAR(LEFT("65x",2)),"A")', 1],
		['STRSAME(UNICHAR("2147483647.9"),UNICHAR(65535))', 1],
		['IFERROR(LEN(UNICHAR("65536")),77)', 77],
		['IFERROR(LEN(UNICHAR("2147483648")),77)', 77],
		['IFERROR(LEN(UNICHAR("1e99999")),77)', 77],
		['IFERROR(LEN(UNICHAR("FALSE")),77)', 77],
		['IFERROR(LEN(UNICHAR(" ")),77)', 77],
	])('matches native UNICHAR scalar text coercion for %s', (formula, expected) => {
		expect(run(formula).value).toBe(expected);
	});

	it('does not hide unsupported native UNICHAR coercion in IFERROR', () => {
		expect(() => run('IFERROR(LEN(UNICHAR("2^6+1")),77)')).toThrow(/as a scalar/);
		expect(() => run('IFERROR(LEN(UNICHAR("2^"&"6+1")),77)')).toThrow(/as a scalar/);
		expect(() => run('IFERROR(LEN(UNICHAR("65 in")),77)')).toThrow(/as a scalar/);
		expect(() => run('IFERROR(LEN(UNICHAR("\t65")),77)')).toThrow(/as a scalar/);
		expect(() => run('IFERROR(LEN(UNICHAR("\u00a065")),77)')).toThrow(/as a scalar/);
		expect(() => run('IFERROR(LEN(UNICHAR(65 cm)),77)')).toThrow(/unit-bearing/);
	});

	it.each([
		['STRSAME(REPLACE("ABCDE",-1,2,"XX"),"ABCDEXX")', 1],
		['STRSAME(REPLACE("ABCDE",2,-1,"XX"),"AXX")', 1],
		['STRSAME(REPLACE("ABCDE",2,-0.9,"XX"),"AXXBCDE")', 1],
		['STRSAME(REPLACE("ABCDE",4294967297,2,"XX"),"XXCDE")', 1],
		['STRSAME(REPLACE("ABCDE",2,4294967297,"XX"),"AXXCDE")', 1],
		['STRSAME(REPLACE("ABCDE",1,4294967296,"XX"),"XXABCDE")', 1],
		['IFERROR(LEN(REPLACE("ABCDE",4294967296,2,"XX")),77)', 77],
		['STRSAME(REPLACE("ABCDE",-1,-1,"XX"),"ABCDEXX")', 1],
		['STRSAME(REPLACE("",1,2,"XX"),"XX")', 1],
		['STRSAME(REPLACE("ABCDE",7,2,"XX"),"ABCDEXX")', 1],
	])('matches native Visio REPLACE scalar positions and lengths for %s', (formula, expected) => {
		expect(number(formula)).toBe(expected);
	});

	it.each([
		['STRSAME(SUBSTITUTE("aaaaa","aa","X"),"XXa")', 1],
		['STRSAME(SUBSTITUTE("aaaaa","aa","X",2),"aXaa")', 1],
		['STRSAME(SUBSTITUTE("aaaaa","aa","X",3),"aaXa")', 1],
		['STRSAME(SUBSTITUTE("aXaX","X","x",-1.9),"aXaX")', 1],
		['STRSAME(SUBSTITUTE("aXaX","X","x",1.9),"axaX")', 1],
		['STRSAME(SUBSTITUTE("aXaX","X","x",4294967297),"axaX")', 1],
		['STRSAME(SUBSTITUTE("aXaX","X","x",-4294967295),"axaX")', 1],
		['IFERROR(LEN(SUBSTITUTE("aXaX","X","x",4294967296)),77)', 77],
		['IFERROR(LEN(SUBSTITUTE("aXaX","X","x",-0.9)),77)', 77],
		['IFERROR(LEN(SUBSTITUTE("AB","","x",0)),77)', 77],
		['STRSAME(SUBSTITUTE("AB","","x",1),"AB")', 1],
		['STRSAME(SUBSTITUTE("aXAx","x","o", ,TRUE),"aoAo")', 1],
		['STRSAME(SUBSTITUTE("aXAx","x","o", ,FALSE),"aXAo")', 1],
		['STRSAME(SUBSTITUTE("aXAx","x","o",1,TRUE),"aoAx")', 1],
		['STRSAME(SUBSTITUTE("aXAx","x","o",1, ),"aXAo")', 1],
		['STRSAME(SUBSTITUTE("aAaA","AA","Z", ,TRUE),"ZZ")', 1],
		['STRSAME(SUBSTITUTE("aXAx","x","$&", ,TRUE),"a$&A$&")', 1],
		['STRSAME(SUBSTITUTE("aXAx","x","o",1," true "),"aoAx")', 1],
		['STRSAME(SUBSTITUTE("aXAx","x","o",1,"FALSE"),"aXAo")', 1],
		['STRSAME(SUBSTITUTE("aXAx","x","o",1,"1e2"),"aoAx")', 1],
		['STRSAME(SUBSTITUTE("aXAx","x","o",1,0.5),"aoAx")', 1],
		['STRSAME(SUBSTITUTE("aXAx","x","o"," 1.9 ",TRUE),"aoAx")', 1],
		['STRSAME(SUBSTITUTE("aXAx","x","o","true",TRUE),"aoAx")', 1],
		['IFERROR(LEN(SUBSTITUTE("aXAx","x","o",1,"")),77)', 77],
		['IFERROR(LEN(SUBSTITUTE("aXAx","x","o","",TRUE)),77)', 77],
	])('matches native Visio SUBSTITUTE for %s', (formula, expected) => {
		expect(number(formula)).toBe(expected);
	});

	it('does not guess locale-dependent case conversion in SUBSTITUTE', () => {
		expect(() => run('LEN(SUBSTITUTE("ÉéÉ","é","x", ,TRUE))')).toThrow(/locale-dependent/);
	});

	it('picks list items with INDEX and joins numbers with &', () => {
		expect(number('LEN(INDEX(0,"abc;d"))')).toBe(3);
		expect(number('LEN(INDEX(2.7,"a;bb;ccc"))')).toBe(3);
		expect(number('LEN(INDEX(5,"a;b;c"))')).toBe(0);
		expect(number('LEN(INDEX(-1,"a;b;c"))')).toBe(0);
		expect(number('LEN("a"&5)')).toBe(2);
		expect(number('LEN("a"&1.5)')).toBe(4);
		expect(number('LEN(5)')).toBe(1);
		expect(number('LEN(1.5)')).toBe(3);
	});

	it.each([
		['LEN(INDEX(1,"red|blues","|"))', 5],
		['LEN(INDEX(1,"a:b::long","::"))', 4],
		['LEN(INDEX(1,"red||gold","|"))', 0],
		['LEN(INDEX(0,"|red|gold","|"))', 0],
		['LEN(INDEX(2,"red|gold|","|"))', 0],
		['LEN(INDEX(9,"red|gold","|"))', 0],
		['LEN(INDEX(0,"red;blues","|"))', 9],
		['LEN(INDEX(1,"red"&UNICHAR(8226)&"blues",UNICHAR(8226)))', 5],
		['LEN(INDEX(1,"red;blues",""))', 5],
		['LEN(INDEX(1,"red;blues",))', 5],
		['INT(INDEX(1,"12|34|56","|"))', 34],
	])('matches native INDEX delimiter semantics for %s', (formula, expected) => {
		expect(number(formula)).toBe(expected);
	});

	it.each([
		['STRSAME(INDEX(54,";1;2;3;",,"ERROR"),"ERROR")', 1],
		['STRSAME(INDEX(9,"red|blue","|",77),"77")', 1],
		['LEN(INDEX(1,"red||gold","|","fallback"))', 0],
		['LEN(INDEX(-1,"red|blue","|","miss"))', 4],
		['LEN(INDEX(9,"red|blue","|",))', 0],
		['IFERROR(LEN(INDEX(0,"red|blue","|",1/0)),77)', 3],
		['IFERROR(LEN(INDEX(9,"red|blue","|",1/0)),77)', 77],
		['LEN(INDEX(0,";red",";","missing"))', 0],
	])('matches native INDEX fallback semantics for %s', (formula, expected) => {
		expect(number(formula)).toBe(expected);
	});

	it('keeps unusual INDEX coercions unsupported', () => {
		expect(() => run('LEN(INDEX(4294967297,"red|blues","|"))')).toThrow(/signed 32-bit/);
		expect(() => run('LEN(INDEX(0,"red|blues",1))')).toThrow(/text delimiter/);
		expect(() => run('LEN(INDEX(9,"red|blues","|",77,88))')).toThrow(/argument count/);
	});

	it('reports ISERROR and IFERROR as the sheet does', () => {
		expect(number('ISERROR(FIND("z","hello"))')).toBe(1);
		expect(number('ISERROR(FIND("l","hello"))')).toBe(0);
		expect(number('IFERROR(FIND("z","hello"),-5)')).toBe(-5);
		expect(number('IFERROR(FIND("l","hello"),-5)')).toBe(3);
		expect(number('IFERROR(1/0,7)')).toBe(7);
		// A function this evaluator cannot run is not an error of the sheet.
		expect(() => run('IFERROR(STRSAMEEX("a","a",1,1033),1)')).toThrow(/locale/);
	});

	it('refuses text it cannot know and text results', () => {
		expect(() => run('LEN(Name)')).toThrow(/Text read from a cell/);
		expect(() => run('MID("abc",1,1)')).toThrow(/does not return a number/);
		expect(() => run('"abc"')).toThrow(/String results/);
		expect(() => run('LEN("a"&Width)')).toThrow(/unit/);
		expect(() => run('LEN()')).toThrow(/argument count/);
		expect(() => run('FIND("a")')).toThrow(/argument count/);
	});

	it('classifies the functions as supported', () => {
		expect(
			analyzeVisioFormula('LEN(MID("hello",2,3))+FIND("l","hello")').unsupportedFunctions,
		).toEqual([]);
		expect(analyzeVisioFormula('STRSAMEEX("a","a",1)').unsupportedFunctions).toEqual([]);
	});
});

describe('ShapeSheet angle, sum and point functions', () => {
	it('labels and converts angles as Visio does', () => {
		expect(run('DEG(90)')).toEqual({ value: 90, unit: 'angle' });
		expect(run('DEG(90 deg)').value).toBeCloseTo(Math.PI / 2, 12);
		expect(run('RAD(90)')).toEqual({ value: Math.PI / 2, unit: 'angle' });
		expect(run('RAD(90 deg)').value).toBeCloseTo(Math.PI / 2, 12);
		expect(run('RAD(180)').value).toBeCloseTo(Math.PI, 12);
		expect(() => run('RAD(Width)')).toThrow(/angle or a number/);
	});

	it('wraps an angle into a turn with ANG360', () => {
		expect(run('ANG360(-90 deg)').value).toBeCloseTo((3 * Math.PI) / 2, 12);
		expect(run('ANG360(450 deg)').value).toBeCloseTo(Math.PI / 2, 12);
		expect(run('ANG360(0)')).toEqual({ value: 0, unit: 'angle' });
		expect(run('ANG360(360 deg)')).toEqual({ value: 0, unit: 'angle' });
		expect(run('ANG360(-0.5 deg)').value).toBeCloseTo(2 * Math.PI - (0.5 * Math.PI) / 180, 12);
	});

	it('adds with SUM and reads PNT coordinates', () => {
		expect(run('SUM(1,2,3)')).toEqual({ value: 6, unit: 'scalar' });
		expect(run('SUM(1 in,2 in)')).toEqual({ value: 3, unit: 'length' });
		expect(() => run('SUM(1 in,2)')).toThrow(/Incompatible/);
		expect(run('PNTX(PNT(3,4))')).toEqual({ value: 3, unit: 'length' });
		expect(run('PNTY(PNT(3,4))')).toEqual({ value: 4, unit: 'length' });
		expect(run('PNTX(PNT(Width*2,4 mm))').value).toBe(6);
		expect(() => run('PNT(3,4)')).toThrow(/does not return a number/);
		expect(() => run('PNTX(3)')).toThrow(/PNT/);
	});

	it('still refuses what Visio documents but this evaluator does not run', () => {
		for (const name of ['ANGLETOPAR', 'LOCTOLOC', 'EVALTEXT'])
			expect(() => run(`${name}(1)`)).toThrow();
	});
});

it('refreshes native SUBSTITUTE-derived values and retains formulas after a resize', async () => {
	const values = [
		{
			name: 'Offset',
			formula: 'FIND("x",SUBSTITUTE("aaaaa","aa","x",Width/1 in))',
			before: 2,
			after: 1,
		},
		{
			name: 'Case',
			formula: 'LEN(SUBSTITUTE("aXAx","x","ooo", ,Width/1 in>1))',
			before: 8,
			after: 6,
		},
		{
			name: 'Occurrence',
			formula: 'IFERROR(LEN(SUBSTITUTE("Xabcx","x","zz",Width/1 in-2,TRUE)),77)',
			before: 77,
			after: 5,
		},
	];
	const inputs = values
		.map(
			({ name, formula, before }) =>
				`<Row N="${name}">${cell('Value', before, formula.replaceAll('"', '&quot;').replaceAll('>', '&gt;'))}</Row>`,
		)
		.join('');
	const dimensions = cell('PinX', 2) + cell('PinY', 2) + cell('Width', 2) + cell('Height', 1);
	const input = await fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', dimensions + rectangle + section('User', inputs))}</Shapes>`,
			},
		],
	});
	const result = await editVsdx(input, [
		{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 1, height: 1 },
	]);
	const archive = await JSZip.loadAsync(result.bytes);
	const root = parseXml(
		await archive.file('visio/pages/page1.xml')!.async('string'),
	).documentElement;
	const cells = new Map(
		Array.from(root.getElementsByTagName('Cell')).map((node) => [
			node.getAttribute('F'),
			node.getAttribute('V'),
		]),
	);
	for (const { formula, after } of values) expect(cells.get(formula)).toBe(String(after));
	expect(result.changedParts).toEqual(['visio/pages/page1.xml']);
});

it('refreshes CHAR- and UNICHAR-derived numeric caches after a resize without rewriting the formulas', async () => {
	const values = [
		{
			name: 'EuroGate',
			formula: 'IF(STRSAME(CHAR(192-64*Width/(1 in)),"€"),100,10)',
			before: 10,
			after: 100,
		},
		{
			name: 'C1Run',
			formula: 'IFERROR(FIND(CHAR(128),CHAR(192-64*Width/(1 in))),0)',
			before: 0,
			after: 1,
		},
		{
			name: 'AsciiGate',
			formula: 'IF(STRSAME(CHAR(162-48*Width/(1 in)),"B"),200,20)',
			before: 200,
			after: 20,
		},
		{
			name: 'UnicodePosition',
			formula: '1+FIND(UNICHAR(Width/(1 in)+64),"ABBA")',
			before: 3,
			after: 2,
		},
		{
			name: 'UnicodeWrapped',
			formula: 'IF(STRSAME(UNICHAR(65600+Width/(1 in)),"A"),11,22)',
			before: 22,
			after: 11,
		},
		{
			name: 'UnicodeBoundary',
			formula: 'IFERROR(LEN(UNICHAR(65534+Width/(1 in))),77)',
			before: 77,
			after: 1,
		},
		{
			name: 'UnicodeTextChoice',
			formula: 'IF(STRSAME(UNICHAR("6"&INT(Width/(1 in)+3)),"A"),11,22)',
			before: 11,
			after: 22,
		},
		{
			name: 'UnicodeTextBoundary',
			formula: 'IFERROR(LEN(UNICHAR("6553"&INT(Width/(1 in)+5))),77)',
			before: 1,
			after: 77,
		},
	];
	const inputs = values
		.map(
			({ name, formula, before }) =>
				`<Row N="${name}">${cell('Value', before, formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;'))}</Row>`,
		)
		.join('');
	const dimensions = cell('PinX', 2) + cell('PinY', 2) + cell('Width', 2) + cell('Height', 1);
	const input = await fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', dimensions + rectangle + section('User', inputs))}</Shapes>`,
			},
		],
	});
	const result = await editVsdx(input, [
		{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 1, height: 1 },
	]);
	const archive = await JSZip.loadAsync(result.bytes);
	const root = parseXml(
		await archive.file('visio/pages/page1.xml')!.async('string'),
	).documentElement;
	const cells = new Map(
		Array.from(root.getElementsByTagName('Cell')).map((node) => [
			node.getAttribute('F'),
			node.getAttribute('V'),
		]),
	);
	for (const { formula, after } of values) expect(cells.get(formula)).toBe(String(after));
	expect(result.changedParts).toEqual(['visio/pages/page1.xml']);
});

it('refreshes text function caches without changing their formulas when a shape is resized', async () => {
	const originalValues = [
		{
			name: 'ReplacePosition',
			formula: 'LEN(REPLACE("ABCDE",4.1-Width/1 in,2,"XX"))',
			before: 5,
			after: 7,
		},
		{
			name: 'ReplaceLength',
			formula: 'LEN(REPLACE("ABCDE",2,4.1-Width/1 in,"XX"))',
			before: 6,
			after: 3,
		},
		{
			name: 'FindPosition',
			formula: 'IFERROR(FIND("L","hello",Width/1 in,TRUE),77)',
			before: 3,
			after: 77,
		},
		{
			name: 'FindCase',
			formula: 'IFERROR(FIND("L","hello",1,Width/1 in>4),77)',
			before: 77,
			after: 3,
		},
		{
			name: 'FindOmittedStart',
			formula: 'IFERROR(FIND("L","hello",,Width/(1 in)>4),77)',
			before: 77,
			after: 3,
		},
		{
			name: 'FindOmittedCase',
			formula: 'FIND("l","hello",INT(Width/(2 in)),)',
			before: 3,
			after: 4,
		},
		{ name: 'Start', formula: 'LEN(LEFT("ABCDE",Width/1 in-0.1))', before: 2, after: 5 },
		{ name: 'Middle', formula: 'LEN(MID("ABCDE",4.1-Width/1 in,2))', before: 2, after: 0 },
		{ name: 'End', formula: 'LEN(RIGHT("ABCDE",Width/1 in-0.1))', before: 2, after: 5 },
		{ name: 'Rest', formula: 'LEN(RIGHT("ABCDE",3.1-Width/1 in))', before: 0, after: 5 },
	];
	const inputs = originalValues
		.map(
			({ name, formula, before }) =>
				`<Row N="${name}">${cell('Value', before, formula.replaceAll('"', '&quot;'))}</Row>`,
		)
		.join('');
	const dimensions = cell('PinX', 2) + cell('PinY', 3) + cell('Width', 3) + cell('Height', 4);
	const input = await fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', dimensions + rectangle + section('User', inputs))}</Shapes>`,
			},
		],
	});
	const result = await editVsdx(input, [
		{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 8, height: 4 },
	]);
	const zip = await JSZip.loadAsync(result.bytes);
	const root = parseXml(await zip.file('visio/pages/page1.xml')!.async('string')).documentElement;
	const caches = new Map<string, number>();
	for (const node of Array.from(root.getElementsByTagName('*'))) {
		const formula = node.getAttribute('F');
		if (formula) caches.set(formula, Number(node.getAttribute('V')));
	}
	for (const { formula, after } of originalValues) expect(caches.get(formula)).toBe(after);
	expect(result.changedParts).toEqual(['visio/pages/page1.xml']);
});

it('recalculates dependent TRIM caches on a VSDX resize and preserves their formulas', async () => {
	const values = [
		{
			name: 'TabEdges',
			formula:
				'LEN(TRIM(LEFT(CHAR(9)&CHAR(9),INT(Width/(1 in)))&"a"&LEFT(UNICHAR(160)&UNICHAR(160),INT(Width/(1 in)))))+INT(Width/(1 in))',
			before: 3,
			after: 2,
		},
		{
			name: 'FirstGap',
			formula:
				'IF(STRSAME(TRIM("a"&LEFT(CHAR(9)&" ",INT(Width/(1 in)))&"b"),"a"&CHAR(9)&"b"),INT(Width/(1 in)),77)',
			before: 2,
			after: 1,
		},
		{
			name: 'CrLf',
			formula: 'LEN(TRIM("a"&LEFT(CHAR(13)&CHAR(10),INT(Width/(1 in)))&"b"))+INT(Width/(1 in))',
			before: 5,
			after: 4,
		},
		{
			name: 'Unicode',
			formula:
				'LEN(TRIM(LEFT(UNICHAR(8239)&UNICHAR(8239),INT(Width/(1 in)))&"a"&UNICHAR(8195)&UNICHAR(8287)&"b"))+INT(Width/(1 in))',
			before: 5,
			after: 4,
		},
	];
	const inputs = values
		.map(
			({ name, formula, before }) =>
				`<Row N="${name}">${cell('Value', before, formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;'))}</Row>`,
		)
		.join('');
	const dimensions = cell('PinX', 2) + cell('PinY', 3) + cell('Width', 2) + cell('Height', 1);
	const input = await fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', dimensions + rectangle + section('User', inputs))}</Shapes>`,
			},
		],
	});
	const result = await editVsdx(input, [
		{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 1, height: 1 },
	]);
	const archive = await JSZip.loadAsync(result.bytes);
	const root = parseXml(
		await archive.file('visio/pages/page1.xml')!.async('string'),
	).documentElement;
	const caches = new Map(
		Array.from(root.getElementsByTagName('Cell')).map((node) => [
			node.getAttribute('F'),
			node.getAttribute('V'),
		]),
	);
	for (const { formula, after } of values) expect(caches.get(formula), formula).toBe(String(after));
	expect(result.changedParts).toEqual(['visio/pages/page1.xml']);
});

it('refreshes numeric REPT-dependent values and keeps the original VSDX formulas', async () => {
	const formulas = [
		['LEN(REPT("ab",Width/(1 in)+1.75))', 6, 4],
		['LEN(TRIM(REPT(" a ",Width/(1 in)+1)))', 5, 3],
		['FIND("ba",REPT("ab",Width/(1 in)+2),3)+INT(Width/(1 in))', 6, 5],
		['IF(STRSAME(REPT("a"&INT(Width/(1 in)),Width/(1 in)),"a1"),10,15)', 15, 10],
	] as const;
	const rows = formulas
		.map(
			([formula, before], index) =>
				`<Row N="Count${index}">${cell('Value', before, formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;'))}</Row>`,
		)
		.join('');
	const drawing = await fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', cell('PinX', 2) + cell('PinY', 3) + cell('Width', 2) + cell('Height', 1) + rectangle + section('User', rows))}</Shapes>`,
			},
		],
	});
	const result = await editVsdx(drawing, [
		{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 1, height: 1 },
	]);
	const archive = await JSZip.loadAsync(result.bytes);
	const root = parseXml(
		await archive.file('visio/pages/page1.xml')!.async('string'),
	).documentElement;
	const values = new Map(
		Array.from(root.getElementsByTagName('Cell')).map((node) => [
			node.getAttribute('F'),
			node.getAttribute('V'),
		]),
	);
	for (const [formula, , after] of formulas)
		expect(values.get(formula), formula).toBe(String(after));
	expect(result.changedParts).toEqual(['visio/pages/page1.xml']);
});

describe('bounded ShapeSheet FORMATEX numeric length pictures', () => {
	it.each([
		['FORMATEX(5.5,"0.00","cm","ft")', '0.18'],
		['FORMATEX(1,"0.000","IN","CM")', '2.540'],
		['FORMATEX(1,"0.000","inch","cm")', '2.540'],
		['FORMATEX(1,"0.000","cm","mm")', '10.000'],
		['FORMATEX(1,"0.000","m","ft")', '3.281'],
		['FORMATEX(1,"0.000","mm","in")', '0.039'],
		['FORMATEX(1,"0.000","ft","m")', '0.305'],
		['FORMATEX(1,"0.00","cm")', '1.00'],
		['FORMATEX(1,"0.00","cm",)', '1.00'],
		['FORMATEX(2 in,"0.00","cm","mm")', '50.80'],
		['FORMATEX(2 in,"0.00",,"ft")', '0.17'],
		['FORMATEX(Width,"0.00",,"cm")', '7.62'],
		['FORMATEX(1234.5,"#,##0.00")', '1,234.50'],
		['FORMATEX(-2.5,"0")', '-3'],
		['FORMATEX(1.005,"0.00")', '1.01'],
		['FORMATEX(3/2,"0.000","in","cm")', '3.810'],
	])('matches native Visio 16 for %s', (formula, value) => {
		expect(number('STRSAME(' + formula + ',"' + value + '")')).toBe(1);
		expect(analyzeVisioFormula('LEN(' + formula + ')').unsupportedFunctions).toEqual([]);
	});

	it.each([
		'FORMATEX(1,"0%")',
		'FORMATEX(1e21,"0.00")',
		'FORMATEX(1,"0.00 u","in","cm")',
		'FORMATEX(1,"0.00",,"cm")',
		'FORMATEX(1,"0.00","cm","unknown")',
		'FORMATEX(2 in,"0.00")',
		'FORMATEX(2 deg,"0.00","in","cm")',
		'FORMATEX("2","0.00","in","cm")',
		'FORMATEX(1,"0.00","cm","ft",1031)',
	])('does not guess display semantics outside the supported subset: %s', (formula) => {
		expect(() => run('LEN(' + formula + ')')).toThrow(/FORMATEX/);
	});
});

it('refreshes FORMATEX-derived values after native-scale width edits without rewriting expressions', async () => {
	const entries = [
		['Matches', 'STRSAME(FORMATEX(Width,"0.00",,"cm"),"15.24")', 0, 1],
		['DecimalPosition', 'FIND(".",FORMATEX(Width,"0.00",,"mm"))', 3, 4],
		['ScalarMatch', 'STRSAME(FORMATEX(Width/(1 in),"0.00","in","cm"),"15.24")', 0, 1],
	] as const;
	const inputs = entries
		.map(
			([name, formula, before]) =>
				'<Row N="' +
				name +
				'">' +
				cell('Value', before, formula.replaceAll('"', '&quot;')) +
				'</Row>',
		)
		.join('');
	const dimensions = cell('PinX', 2) + cell('PinY', 2) + cell('Width', 3) + cell('Height', 4);
	const original = await fixture({
		pages: [
			{
				id: '0',
				contents:
					'<Shapes>' + shape('1', dimensions + rectangle + section('User', inputs)) + '</Shapes>',
			},
		],
	});
	const resize = { type: 'resize-shape' as const, pageId: '0', shapeId: '1', width: 6, height: 2 };
	const edited = await editVsdx(original, [resize]);
	expect(edited.changedParts).toEqual(['visio/pages/page1.xml']);
	expect(edited.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
	const saved = async (bytes: Uint8Array) => {
		const archive = await JSZip.loadAsync(bytes);
		return new Map(
			Array.from(
				parseXml(
					await archive.file('visio/pages/page1.xml')!.async('string'),
				).documentElement.getElementsByTagName('Cell'),
			).map((node) => [node.getAttribute('F'), node.getAttribute('V')]),
		);
	};
	const next = await saved(edited.bytes);
	const restored = await saved(
		(await editVsdx(edited.bytes, [{ ...resize, width: 3, height: 4 }])).bytes,
	);
	for (const [, formula, before, after] of entries) {
		expect(next.get(formula)).toBe(String(after));
		expect(restored.get(formula)).toBe(String(before));
	}
});
