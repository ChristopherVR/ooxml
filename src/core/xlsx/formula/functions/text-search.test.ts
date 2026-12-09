import { describe, expect, it } from 'vitest';
import { calc, calcArray, E, type CellSpec } from '../test-helpers';

describe.each(['FIND', 'FINDB'])('%s start_num (Excel 16)', (name) => {
	it.each([
		['"","",1.9', 1],
		['"","a",2.9', 2],
		['"","abc",4.9', 4],
		['"","abc","4.9"', 4],
		['"","abc",B1', 4],
		['"","ab ",4.9', 4],
		['"c","abc",3.99', 3],
		['"c","abc",4.9', E.VALUE],
		['"","abc",5.9', E.VALUE],
		['"","abc",0.99', E.VALUE],
		['"","abc",', E.VALUE],
		['"","abc",NA()', E.NA],
	])('validates the truncated one-based position (%s)', (args, expected) => {
		expect(calc(name + '(' + args + ')', { B1: '4.9' })).toEqual(expected);
	});

	it('applies the bound to each spilled start independently', () => {
		expect(calcArray(name + '("","abc",{2.1,3.99,4.9,5})', {}, 1, 4)).toEqual([[2, 3, 4, E.VALUE]]);
	});
});

describe.each(['SEARCH', 'SEARCHB'])('%s start_num (Excel 16)', (name) => {
	it.each([
		['"","a",1.9', 1],
		['"a","a",1.9', 1],
		['"","abc",3.00001', 3],
		['"","abc",3.99', 3],
		['"","abc","3.99"', 3],
		['"","abc",B1', 3],
		['"*","abc",3.99', 3],
		['"?","abc",3.99', 3],
		['"B","bAb",3.99', 3],
		['" ","ab ",3.99', 3],
		['"z","a😀z",4.9', 4],
		['"","abc",4', E.VALUE],
		['"","abc",4.9', E.VALUE],
		['"","",1.9', E.VALUE],
		['"","abc",0.99', E.VALUE],
		['"","abc",', E.VALUE],
		['"","abc",1/0', E.DIV0],
	])('validates the truncated one-based position (%s)', (args, expected) => {
		expect(calc(name + '(' + args + ')', { B1: 3.99 })).toEqual(expected);
	});

	it('retains typed errors alongside valid positions in a range of starts', () => {
		const cells: Record<string, CellSpec> = { B1: 2.1, B2: 3.99, B3: 4.9 };
		expect(calcArray(name + '("","abc",B1:B3)', cells, 3, 1)).toEqual([[2], [3], [E.VALUE]]);
	});
});
