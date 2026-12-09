import { describe, expect, it } from 'vitest';
import { calc, calcArray, E } from '../test-helpers';

describe('SUBSTITUTE occurrence selection (Excel 16)', () => {
	it.each([
		['"banana","ana","X"', 'bXna'],
		['"banana","ana","X",2', 'banX'],
		['"banana","ana","X",3', 'banana'],
		['"aaaaa","aa","X",2.9', 'aXaa'],
		['"aaaaa","aa","X","2"', 'aXaa'],
		['"banana","","X"', 'banana'],
		['"abc","b","X",2147483646.9', 'abc'],
		['"abc","","X","2147483646"', 'abc'],
	])('preserves literal matching and a numeric selection (%s)', (args, expected) => {
		expect(calc('SUBSTITUTE(' + args + ')')).toEqual(expected);
	});

	it.each([
		['"abc","b","X",TRUE', E.VALUE],
		['"abc","b","X",1=1', E.VALUE],
		['"abc","b","X",B2', E.VALUE],
		['"abc","","X",TRUE', E.VALUE],
		['"abc","","X",FALSE', E.VALUE],
		['"abc","","X",0', E.VALUE],
		['"abc","","X",0.9', E.VALUE],
		['"abc","","X",-1', E.VALUE],
		['"abc","","X",', E.VALUE],
		['"abc","","X",B1', E.VALUE],
		['"abc","","X","not an occurrence"', E.VALUE],
		['"abc","","X",NA()', E.NA],
		['"abc","","X",1/0', E.DIV0],
		['"abc","","X",B3', 'abc'],
		['"abc","","X",2147483647', E.VALUE],
		['"abc","b","X",2147483647.9', E.VALUE],
		['"abc","z","X",1E50', E.VALUE],
		['"abc","","X",2.8', 'abc'],
	])('validates the supplied occurrence before looking for a match (%s)', (args, expected) => {
		expect(calc('SUBSTITUTE(' + args + ')', { B2: true, B3: 2 })).toEqual(expected);
	});

	it('validates each selected occurrence in a spill without replacing valid siblings', () => {
		expect(calcArray('SUBSTITUTE("aaaaa","aa","X",{TRUE,FALSE,2})', {}, 1, 3)).toEqual([
			[E.VALUE, E.VALUE, 'aXaa'],
		]);
	});
});
