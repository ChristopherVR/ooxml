import { describe, expect, it } from 'vitest';
import { calc, calcArray, E } from '../test-helpers';
import { FUNCTION_CATALOG, getFunction } from './registry';

describe('FUNCTION_CATALOG', () => {
	it('lists well over 150 implemented functions with unique names', () => {
		const names = FUNCTION_CATALOG.map((f) => f.name);
		expect(names.length).toBeGreaterThanOrEqual(150);
		expect(new Set(names).size).toBe(names.length);
	});

	it('documents every function', () => {
		for (const info of FUNCTION_CATALOG) {
			expect(info.syntax.startsWith(`${info.name}(`)).toBe(true);
			expect(info.description.length).toBeGreaterThan(5);
			expect(info.description).not.toContain(String.fromCharCode(0x2014));
			expect(getFunction(info.name)).toBeDefined();
		}
	});

	it('organises functions by category', () => {
		const categories = new Set(FUNCTION_CATALOG.map((f) => f.category));
		for (const c of [
			'Math & Trig',
			'Statistical',
			'Logical',
			'Text',
			'Date & Time',
			'Lookup & Reference',
			'Information',
			'Financial',
			'Engineering',
		]) {
			expect(categories).toContain(c);
		}
	});
});

describe('TEXTBEFORE and TEXTAFTER occurrence direction', () => {
	it.each([
		['TEXTBEFORE("ababa","aba",-1)', 'ab'],
		['TEXTAFTER("ababa","aba",-1)', ''],
		['TEXTAFTER("ababa","aba",1)', 'ba'],
		['TEXTBEFORE("aaaa","aaa",-1)', 'a'],
		['TEXTBEFORE("aaaa","aaa",-2)', E.NA],
		['TEXTBEFORE("xababayababay","aba",-2)', 'xab'],
		['TEXTAFTER("xababayababay","aba",-2)', 'yababay'],
		['TEXTAFTER("xxAbAbA","ABA",-1,1)', ''],
		['TEXTBEFORE("xxabc",{"abc","b"},-1)', 'xxa'],
		['TEXTAFTER("xxabc",{"abc","b"},-1)', 'c'],
		['TEXTAFTER("xxabc",{"b","bc"},-1)', ''],
		['TEXTAFTER("xxabc",{"bc","b"},-1)', ''],
		['TEXTAFTER("ababa","aba",-2,0,1,"N")', 'ababa'],
		['TEXTAFTER("abc","b",-3,0,1,"N")', 'N'],
	])('matches Excel 16 for %s', (formula, expected) => {
		expect(calc(formula)).toEqual(expected);
	});
});

describe('TEXTBEFORE and TEXTAFTER optional arguments', () => {
	it.each([
		['"a,b",",",,0,0,"fallback"', 'a', 'b'],
		['"a,b",",",Z1,0,0,"fallback"', E.VALUE, E.VALUE],
		['"a,b",",",0,0,0,"fallback"', E.VALUE, E.VALUE],
		['"a,b",",","1",,,"fallback"', 'a', 'b'],
		['"a,b",",",TRUE,,,"fallback"', 'a', 'b'],
		['"a,b",",",0.9,,,"fallback"', E.VALUE, E.VALUE],
		['"a,b",",",-0.9,,,"fallback"', 'a', 'b'],
		['"a,b",",",-1.9,,,"fallback"', 'fallback', 'fallback'],
		['"ab",",",3,,,"fallback"', E.VALUE, E.VALUE],
		['"ab",",",-3,,,"fallback"', E.VALUE, E.VALUE],
		['"aaa","a",4,0,1,"fallback"', E.VALUE, E.VALUE],
		['"aaa","a",3.1,0,1,"fallback"', 'aa', ''],
		['"a,A","A",1,0.9,0,"fallback"', 'a,', ''],
		['"a,A","A",1,1.9,0,"fallback"', '', ',A'],
		['"a,A","A",1,"1",0,"fallback"', '', ',A'],
		['"a,A","A",1,-1,0,"fallback"', E.VALUE, E.VALUE],
		['"a,A","A",1,"TRUE",0,"fallback"', E.VALUE, E.VALUE],
		['"abc","-",1,0,0.9,"fallback"', 'fallback', 'fallback'],
		['"abc","-",1,0,"1","fallback"', 'abc', ''],
		['"abc","-",1,0,TRUE,"fallback"', 'abc', ''],
		['"abc","-",1,0,2,"fallback"', E.VALUE, E.VALUE],
		['"abc","-",1,0,"TRUE","fallback"', E.VALUE, E.VALUE],
		['"",","', E.NA, E.NA],
		['"",",",,,1,"fallback"', 'fallback', 'fallback'],
		['"",",",1,0,0,"fallback"', E.VALUE, E.VALUE],
		['"ab","",4,,,"fallback"', '', 'ab'],
		['"ab","",-3,,,"fallback"', 'ab', ''],
		['"ab","",0,,,"fallback"', E.VALUE, E.VALUE],
		['"a","",1,0,2,"fallback"', E.VALUE, E.VALUE],
		['"a:b,c",{"",":"},2', '', 'a:b,c'],
		['"a:b,c",{":",""},-1', 'a:b,c', ''],
		['"abc","-",,,,Z1', '', ''],
		['"abc","-",,,,0', '0', '0'],
		['"abc","-",,,,FALSE', 'FALSE', 'FALSE'],
		['"abc","-",,,,', E.NA, E.NA],
		['"a,b",",",,,,NA()', 'a', 'b'],
	])('matches Excel 16 for (%s)', (args, before, after) => {
		expect(calc(`TEXTBEFORE(${args})`)).toEqual(before);
		expect(calc(`TEXTAFTER(${args})`)).toEqual(after);
	});

	it('broadcasts array fallbacks and keeps empty fallback cells as text', () => {
		expect(calcArray('TEXTBEFORE("abc","-",,,,{"A","B"})', {}, 1, 2)).toEqual([['A', 'B']]);
		expect(calcArray('TEXTAFTER("a,b",",",,,,{"A","B"})', {}, 1, 2)).toEqual([['b', 'b']]);
		expect(calcArray('TEXTBEFORE("abc","-",,,,Z1:Z2)', { Z2: 'next' }, 2, 1)).toEqual([
			[''],
			['next'],
		]);
	});
});

describe('TEXTBEFORE and TEXTAFTER empty delimiter boundaries', () => {
	it.each([
		['"a",""', 'a', ''],
		['"a","",-1', 'a', ''],
		['" ","",2,0,1,"miss"', ' ', ''],
		['"\u00e9","",1,1,0,NA()', '\u00e9', ''],
		['"\u0301",{"-",""},1,0,1,"miss"', '\u0301', ''],
		['"a","",0,0,1,"miss"', E.VALUE, E.VALUE],
		['"a","",1,0,2,"miss"', E.VALUE, E.VALUE],
		['"","",1', '', ''],
		['"ab","",2', '', 'ab'],
		['"ab","",-2', 'ab', ''],
		['"\u{1F642}",""', '', '\u{1F642}'],
		['"e\u0301",""', '', 'e\u0301'],
	])('matches Excel 16 for (%s)', (args, before, after) => {
		expect(calc(`TEXTBEFORE(${args})`)).toEqual(before);
		expect(calc(`TEXTAFTER(${args})`)).toEqual(after);
	});

	it('uses the empty delimiter when a range also has an exact match', () => {
		expect(calc('TEXTBEFORE("a",Z1)')).toBe('a');
		expect(calc('TEXTBEFORE("a",Z1:Z2)', { Z2: 'a' })).toBe('a');
		expect(calc('TEXTAFTER("a",Z1:Z2)', { Z1: 'a', Z2: '' })).toBe('');
	});
});

describe('TEXTBEFORE and TEXTAFTER delimiter length limits', () => {
	it.each([
		['"a","long"', E.NA, E.NA],
		['"a","long",,0,1,"miss"', 'miss', 'miss'],
		['"a","long",1', E.VALUE, E.VALUE],
		['"ab","long",-1,0,1,"miss"', E.VALUE, E.VALUE],
		['"abcd","cd",3,0,0,"miss"', 'miss', 'miss'],
		['"abcd","cd",-4,0,1,"miss"', E.VALUE, E.VALUE],
		['"ab","ab",2,0,1,"miss"', E.VALUE, E.VALUE],
		['"ab",{"abc","de"},1,0,1,"miss"', 'ab', ''],
		['"ab",{"de","abc"},-2,0,1,"miss"', E.VALUE, E.VALUE],
		['"ab",{"abc","b"},-1,0,0,"miss"', 'a', ''],
		['"\u{1F642}","ab",1,0,0,"miss"', 'miss', 'miss'],
		['"\u{1F642}","abc",1,0,0,"miss"', E.VALUE, E.VALUE],
	])('matches Excel 16 for (%s)', (args, before, after) => {
		expect(calc(`TEXTBEFORE(${args})`)).toEqual(before);
		expect(calc(`TEXTAFTER(${args})`)).toEqual(after);
	});
});

describe('TEXTBEFORE, TEXTAFTER and TEXTSPLIT delimiter offsets', () => {
	it.each([
		['TEXTBEFORE("İaBc","b",1,1)', 'İa'],
		['TEXTAFTER("İaBc","b",1,1)', 'c'],
		['TEXTBEFORE("İaBİcBz","b",-1,1)', 'İaBİc'],
		['TEXTAFTER("İaBİcBz","b",-2,1)', 'İcBz'],
		['TEXTAFTER("xİb","İ",1,1)', 'b'],
		['TEXTAFTER("xİb","i",1,1)', 'b'],
		['TEXTAFTER("xİb","I",1,1)', 'b'],
		['TEXTAFTER("xİb","i\u0307",1,1)', E.NA],
		['TEXTAFTER("xi\u0307Y","İ",1,1)', '\u0307Y'],
		['TEXTAFTER("xİb","İ",1,0)', 'b'],
		['TEXTAFTER("İaBc","b",1,0)', E.NA],
	])('matches the Excel 16 source positions for %s', (formula, expected) => {
		expect(calc(formula)).toEqual(expected);
	});

	it('keeps the original characters in spills with insensitive delimiters', () => {
		expect(calcArray('TEXTSPLIT("İaBİcDz",{"b","d"},,FALSE,1)', {}, 1, 3)).toEqual([
			['İa', 'İc', 'z'],
		]);
		expect(calcArray('TEXTSPLIT("İaBİcDz","b","d",FALSE,1)', {}, 2, 2)).toEqual([
			['İa', 'İc'],
			['z', E.NA],
		]);
	});
});

describe('insensitive Greek sigma delimiters', () => {
	it.each([
		['TEXTBEFORE("A\u03a3B\u03a3","\u03a3",1,1)', 'A\u03a3B'],
		['TEXTBEFORE("A\u03a3B\u03a3","\u03a3",-1,1)', 'A\u03a3B'],
		['TEXTAFTER("A\u03c2B","\u03a3",1,1)', 'B'],
		['TEXTBEFORE("A\u03c3B","\u03a3",1,1)', E.NA],
		['TEXTBEFORE("\u03a3A","\u03a3",1,1)', E.NA],
		['TEXTAFTER("A\u03a31X","\u03c3",1,1)', '1X'],
		['TEXTAFTER("A\u03a3\u0027X","\u03c2",1,1)', '\u0027X'],
		['TEXTAFTER("A\u03a3\u2019X","\u03c3",1,1)', '\u2019X'],
		['TEXTAFTER("A\u03a3\u0301","\u03c3",1,1)', '\u0301'],
		['TEXTAFTER("A\u03a3\u{1f600}","\u03c3",1,1)', '\u{1f600}'],
		['TEXTBEFORE("A\u03a3B\u03a3","\u03a3",1,0)', 'A'],
	])('matches Excel 16 for %s', (formula, expected) => {
		expect(calc(formula)).toEqual(expected);
	});

	it('applies the same folding on either split axis without changing original text', () => {
		expect(calcArray('TEXTSPLIT("A\u03a3B;C\u03a3","\u03a3",";",FALSE,1,"pad")', {}, 2, 2)).toEqual(
			[
				['A\u03a3B', 'pad'],
				['C', ''],
			],
		);
		expect(calcArray('TEXTSPLIT("A\u03a3B;C\u03a3",";","\u03a3",FALSE,1,"pad")', {}, 2, 2)).toEqual(
			[
				['A\u03a3B', 'C'],
				['', 'pad'],
			],
		);
	});
});

describe('distinct Unicode characters in insensitive delimiter searches', () => {
	it.each([
		['\u212a', 'K', 'k'],
		['\u212b', '\u00c5', '\u00e5'],
		['\u2126', '\u03a9', '\u03c9'],
		['\u1e9e', '\u00df', '\u00df'],
	])('preserves %s instead of equating it to %s or %s', (distinct, uppercase, lowercase) => {
		const source = `a${distinct}b${uppercase}c`;
		expect(calc(`TEXTBEFORE("${source}","${lowercase}",1,1)`)).toBe(`a${distinct}b`);
		expect(calc(`TEXTBEFORE("${source}","${distinct}",-1,1)`)).toBe('a');
		expect(calc(`TEXTAFTER("${source}","${distinct}",-1,1)`)).toBe(`b${uppercase}c`);
		expect(calc(`TEXTAFTER("${source}","${lowercase}",1,1)`)).toBe('c');
		expect(calc(`TEXTAFTER("${source}","${distinct}",2,1)`)).toEqual(E.NA);
	});

	it('keeps original text and padding when splitting either axis', () => {
		const source = '1\u212a2|3K4';
		expect(calcArray(`TEXTSPLIT("${source}","\u212a","|",FALSE,1,"pad")`, {}, 2, 2)).toEqual([
			['1', '2'],
			['3K4', 'pad'],
		]);
		expect(calcArray(`TEXTSPLIT("${source}","|","\u212a",FALSE,1,"pad")`, {}, 2, 2)).toEqual([
			['1', 'pad'],
			['2', '3K4'],
		]);
	});
});

describe('script-specific casing in insensitive delimiters', () => {
	it.each([
		['\u{10400}', '\u{10428}'],
		['\u1c90', '\u10d0'],
		['\u13a0', '\uab70'],
		['\u10a0', '\u2d00'],
		['\u2c00', '\u2c30'],
		['\u2c80', '\u2c81'],
		['\u{104b0}', '\u{104d8}'],
		['\u{10570}', '\u{10597}'],
		['\u{10c80}', '\u{10cc0}'],
		['\u{118a0}', '\u{118c0}'],
		['\u{16e40}', '\u{16e60}'],
		['\u{1e900}', '\u{1e922}'],
	])('keeps %s and %s distinct while matching repeated original code points', (upper, lower) => {
		const source = `a${upper}b${lower}c${upper}d`;
		expect(calc(`TEXTBEFORE("${source}","${lower}",1,1)`)).toBe(`a${upper}b`);
		expect(calc(`TEXTBEFORE("${source}","${upper}",-2,1)`)).toBe('a');
		expect(calc(`TEXTAFTER("${source}","${upper}",-2,1)`)).toBe(`b${lower}c${upper}d`);
		expect(calc(`TEXTAFTER("${source}","${lower}",1,1)`)).toBe(`c${upper}d`);
		const grid = `1${upper}2|3${lower}4`;
		expect(calcArray(`TEXTSPLIT("${grid}","${upper}","|",FALSE,1,"pad")`, {}, 2, 2)).toEqual([
			['1', '2'],
			[`3${lower}4`, 'pad'],
		]);
		expect(calcArray(`TEXTSPLIT("${grid}","|","${upper}",FALSE,1,"pad")`, {}, 2, 2)).toEqual([
			['1', 'pad'],
			['2', `3${lower}4`],
		]);
	});
});

describe('TEXTSPLIT row and column delimiters', () => {
	it.each([
		['TEXTSPLIT("a/b/c","/","/")', '{"a","b","c"}'],
		['TEXTSPLIT("a--b","-","--")', '{"a","","b"}'],
		['TEXTSPLIT("a--b","--","-")', '{"a","b"}'],
		['TEXTSPLIT("a|-b","-","|-")', '{"a";"b"}'],
		['TEXTSPLIT("a|-b","|-","-")', '{"a","b"}'],
		['TEXTSPLIT("a--b",{"-","--"})', '{"a","b"}'],
		['TEXTSPLIT("a--b",",",{"-","--"})', '{"a";"b"}'],
		['TEXTSPLIT("aXbX","x","X",FALSE,1)', '{"a","b",""}'],
		['TEXTSPLIT("a,;,;b,c",",",";",TRUE)', '{"a",#N/A;"b","c"}'],
		['TEXTSPLIT("a,;,;b,c",",",";",FALSE)', '{"a","";"","";"b","c"}'],
		['TEXTSPLIT(";,x,;",",",";",TRUE)', '{"x"}'],
	])('matches Excel 16 for %s', (formula, expected) => {
		expect(calc(`ARRAYTOTEXT(${formula},1)`)).toEqual(expected);
	});

	it('drops rows with no retained cells and only pads rows that remain', () => {
		expect(calcArray('TEXTSPLIT("a,b;,;c",",",";",TRUE,0,"PAD")', {}, 2, 2)).toEqual([
			['a', 'b'],
			['c', 'PAD'],
		]);
		expect(calc('TEXTSPLIT(";,",",",";",TRUE)')).toEqual(E.CALC);
	});
});

describe('TEXTSPLIT argument validation', () => {
	it.each([
		['TEXTSPLIT("",",")', E.VALUE],
		['TEXTSPLIT("abc","")', E.VALUE],
		['TEXTSPLIT("a,b","",",")', E.VALUE],
		['TEXTSPLIT("a,b",",","")', E.VALUE],
		['TEXTSPLIT("a,b",{"",","})', E.VALUE],
		['TEXTSPLIT("a,b",A35,",")', E.VALUE],
		['TEXTSPLIT("",#N/A)', E.NA],
		['TEXTSPLIT("abc","",,#N/A)', E.NA],
		['TEXTSPLIT("abc","",,,#N/A)', E.NA],
		['TEXTSPLIT("a,b",,",")', '{"a";"b"}'],
		['TEXTSPLIT("a,b",",",)', '{"a","b"}'],
		['TEXTSPLIT("a,,b",",",,"false")', '{"a","","b"}'],
		['TEXTSPLIT("a,,b",",",,"TRUE")', '{"a","b"}'],
		['TEXTSPLIT("a,,b",",",," true ")', E.VALUE],
		['TEXTSPLIT("a,,b",",",,"0")', E.VALUE],
		['TEXTSPLIT("a,,b",",",,0.1)', '{"a","b"}'],
		['TEXTSPLIT("aXb","x",,,-0.9)', '{"aXb"}'],
		['TEXTSPLIT("aXb","x",,,-1.1)', E.VALUE],
		['TEXTSPLIT("aXb","x",,,1.9)', '{"a","b"}'],
		['TEXTSPLIT("aXb","x",,,2)', E.VALUE],
		['TEXTSPLIT("aXb","x",,,"1")', '{"a","b"}'],
		['TEXTSPLIT("aXb","x",,,"TRUE")', E.VALUE],
		['TEXTSPLIT("a,b;c",",",";",FALSE,0,)', '{"a","b";"c",}'],
	])('matches Excel 16 for %s', (formula, expected) => {
		const actual = typeof expected === 'string' ? calc(`ARRAYTOTEXT(${formula},1)`) : calc(formula);
		expect(actual).toEqual(expected);
	});
});

describe('dynamic array functions', () => {
	const data = { A1: 3, A2: 1, A3: 2, B1: 'c', B2: 'a', B3: 'b' };

	it('SORT and SORTBY spill sorted rows', () => {
		expect(calcArray('SORT(A1:B3)', data, 3, 2)).toEqual([
			[1, 'a'],
			[2, 'b'],
			[3, 'c'],
		]);
		expect(calcArray('SORT(A1:B3,2,-1)', data, 3, 2)).toEqual([
			[3, 'c'],
			[2, 'b'],
			[1, 'a'],
		]);
		expect(calcArray('SORTBY(B1:B3,A1:A3)', data, 3, 1)).toEqual([['a'], ['b'], ['c']]);
	});

	it('FILTER keeps matching rows and reports #CALC! when nothing matches', () => {
		expect(calcArray('FILTER(A1:B3,A1:A3>1)', data, 2, 2)).toEqual([
			[3, 'c'],
			[2, 'b'],
		]);
		expect(calc('FILTER(A1:A3,A1:A3>5)', data)).toEqual(E.CALC);
		expect(calc('FILTER(A1:A3,{1,0})', data)).toEqual(E.VALUE);
	});

	it('UNIQUE compares text case-insensitively', () => {
		expect(calcArray('UNIQUE({"a";"A";"b";"a"})', {}, 3, 1)).toEqual([['a'], ['b'], [null]]);
		expect(calcArray('UNIQUE({1,1,2},TRUE)', {}, 1, 3)).toEqual([[1, 2, null]]);
	});

	it('SEQUENCE, RANDARRAY and MAKEARRAY produce the requested shape', () => {
		expect(calcArray('SEQUENCE(2,2,0,-1)', {}, 2, 2)).toEqual([
			[0, -1],
			[-2, -3],
		]);
		expect(calc('SEQUENCE(0)')).toEqual(E.CALC);
		const random = calcArray('RANDARRAY(2,2,1,6,TRUE)', {}, 2, 2).flat();
		expect(
			random.every((v) => typeof v === 'number' && Number.isInteger(v) && v >= 1 && v <= 6),
		).toBe(true);
		expect(calcArray('MAKEARRAY(2,2,LAMBDA(r,c,r&c))', {}, 2, 2)).toEqual([
			['11', '12'],
			['21', '22'],
		]);
	});

	it('XLOOKUP returns whole rows from a 2D return array', () => {
		expect(calcArray('XLOOKUP("b",B1:B3,A1:B3)', data, 1, 2)).toEqual([[2, 'b']]);
		expect(calc('XLOOKUP(1,A1:A3,B1:B2)', data)).toEqual(E.VALUE);
	});

	it('TRANSPOSE, TOCOL and TEXTSPLIT pad and reshape', () => {
		expect(calcArray('TRANSPOSE(A1:A3)', data, 1, 3)).toEqual([[3, 1, 2]]);
		expect(calcArray('TEXTSPLIT("a,b;c",",",";")', {}, 2, 2)).toEqual([
			['a', 'b'],
			['c', E.NA],
		]);
		expect(calcArray('TOCOL({1,2;3,4},0,TRUE)', {}, 4, 1)).toEqual([[1], [3], [2], [4]]);
	});

	it('FREQUENCY and MODE.MULT return vertical arrays', () => {
		expect(calcArray('FREQUENCY({1,2,3,4,5},{2,4})', {}, 3, 1)).toEqual([[2], [2], [1]]);
		expect(calcArray('MODE.MULT({1,1,2,2,3})', {}, 2, 1)).toEqual([[1], [2]]);
	});

	it('ROW and COLUMN spill for multi-cell references', () => {
		expect(calcArray('ROW(B2:B4)', {}, 3, 1)).toEqual([[2], [3], [4]]);
		expect(calcArray('COLUMN(B2:D2)', {}, 1, 3)).toEqual([[2, 3, 4]]);
	});

	it('MMULT and MINVERSE spill matrices', () => {
		expect(calcArray('MMULT({1,2;3,4},{1,0;0,1})', {}, 2, 2)).toEqual([
			[1, 2],
			[3, 4],
		]);
		expect(calc('MINVERSE({1,2;2,4})')).toEqual(E.NUM);
		// Every pivot is taken from another row, so the rows and columns of the inverse move back.
		expect(calcArray('MINVERSE({0,2,0;0,0,4;1,0,0})', {}, 3, 3)).toEqual([
			[0, 0, 1],
			[0.5, 0, 0],
			[0, 0.25, 0],
		]);
		expect(
			calcArray('MINVERSE({4,7;2,6})', {}, 2, 2)
				.flat()
				.map((v) => Number(v).toFixed(12)),
		).toEqual(['0.600000000000', '-0.700000000000', '-0.200000000000', '0.400000000000']);
		expect(calc('MDETERM({0,2,0;0,0,4;1,0,0})')).toBe(8);
		expect(calc('MDETERM({3,6,1;1,1,0;3,10,2})')).toBeCloseTo(1, 12);
		expect(calc('MMULT({1,2},{1,2})')).toEqual(E.VALUE);
	});
});

describe('argument handling edge cases', () => {
	it('distinguishes omitted and empty optional arguments', () => {
		expect(calc('VLOOKUP(2,{1,"a";3,"b"},2)')).toBe('a');
		expect(calc('VLOOKUP(2,{1,"a";3,"b"},2,)')).toEqual(E.NA);
		expect(calc('ROUND(2.567,)')).toBe(3);
	});

	it('criteria match numbers, numeric text, blanks and wildcards', () => {
		const cells = { A1: 5, A2: '5', A3: 'x5', A5: 'a~b', A6: 'a*b' };
		expect(calc('COUNTIF(A1:A6,5)', cells)).toBe(2);
		expect(calc('COUNTIF(A1:A6,"=")', cells)).toBe(1);
		expect(calc('COUNTIF(A1:A6,"*5")', cells)).toBe(2);
		expect(calc('COUNTIF(A1:A6,"a~*b")', cells)).toBe(1);
		expect(calc('COUNTIF(A1:A6,">4")', cells)).toBe(1);
		expect(calc('SUMIF(A1:A6,"<>x5")', cells)).toBe(5);
	});

	it('SUMIF resizes the sum range from its top-left cell', () => {
		expect(calc('SUMIF(A1:A3,">0",B1)', { A1: 1, A2: 0, A3: 2, B1: 10, B2: 20, B3: 30 })).toBe(40);
		expect(calc('SUMIFS(B1:B3,A1:A2,">0")', { A1: 1, B1: 1 })).toEqual(E.VALUE);
	});

	it('SUBTOTAL ignores nested subtotals', () => {
		expect(calc('SUBTOTAL(9,A1:A3)', { A1: 1, A2: 2, A3: '=SUBTOTAL(9,A1:A2)' })).toBe(3);
	});

	it('aggregates ignore text and logicals in ranges but coerce direct arguments', () => {
		expect(calc('SUM(A1:A3)', { A1: 1, A2: '2', A3: true })).toBe(1);
		expect(calc('SUM(1,"2",TRUE)')).toBe(4);
		expect(calc('SUM("x")')).toEqual(E.VALUE);
		expect(calc('AVERAGE(A1:A2)', { A1: 'a' })).toEqual(E.DIV0);
		expect(calc('MAX(A1:A2)', { A1: 'a' })).toBe(0);
	});

	it('IF evaluates only the chosen branch', () => {
		expect(calc('IF(TRUE,1,NOSUCH())')).toBe(1);
		expect(calc('IFERROR(1/0,NOSUCH())')).toEqual(E.NAME);
		expect(calcArray('IF({1,0},"y","n")', {}, 1, 2)).toEqual([['y', 'n']]);
	});

	it('text functions validate their arguments', () => {
		expect(calc('LEFT("abc",-1)')).toEqual(E.VALUE);
		expect(calc('REPT("x",40000)')).toEqual(E.VALUE);
		expect(calc('CHAR(0)')).toEqual(E.VALUE);
		expect(calc('FIND("z","abc")')).toEqual(E.VALUE);
		expect(calc('CODE("")')).toEqual(E.VALUE);
	});

	it('date functions reject out-of-range serials', () => {
		expect(calc('DAY(-1)')).toEqual(E.NUM);
		expect(calc('YEAR(3000000)')).toEqual(E.NUM);
		expect(calc('DATEDIF(2,1,"D")')).toEqual(E.NUM);
		expect(calc('WEEKDAY(1,9)')).toEqual(E.NUM);
	});

	it('financial solvers report #NUM! without a sign change', () => {
		expect(calc('IRR({1,2,3})')).toEqual(E.NUM);
		expect(calc('PMT(0.1,0,100)')).toEqual(E.NUM);
	});

	it('engineering conversions validate digits and widths', () => {
		expect(calc('BIN2DEC("102")')).toEqual(E.NUM);
		expect(calc('DEC2BIN(512)')).toEqual(E.NUM);
		expect(calc('DEC2BIN(3,1)')).toEqual(E.NUM);
		expect(calc('HEX2OCT("1F",4)')).toBe('0037');
	});
});
