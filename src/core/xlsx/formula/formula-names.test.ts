import { describe, expect, it } from 'vitest';
import { parseStructured } from './structured';

// The item text of a structured reference is looked up among the real
// specials (`#All`, `#Data`, ...); a column called like a member of Object.prototype is a column.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

describe('structured reference item names', () => {
	it('still reads a real special', () => {
		expect(parseStructured('Table1[#Headers]', 'Table1').specials).toEqual(['#Headers']);
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads Table1[${name}] as the column ${name}`, () => {
			const parsed = parseStructured(`Table1[${name}]`, 'Table1');
			const unknown = parseStructured('Table1[notAName]', 'Table1');
			expect(parsed.specials).toEqual(unknown.specials);
			expect(parsed.specials).toEqual([]);
			expect(parsed.column).toBe(name);
		});

		it(`reads Table1[[#Data],[${name}]] with ${name} as a column`, () => {
			const parsed = parseStructured(`Table1[[#Data],[${name}]]`, 'Table1');
			expect(parsed.specials).toEqual(['#Data']);
			expect(parsed.column).toBe(name);
		});
	}
});
