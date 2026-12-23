import { describe, expect, it } from 'vitest';
import { cffKeying, dictEntries, readIndex, readTopDict } from './cff';
import { readCidKeyedCff } from './cff-cid';
import { inlineSubroutines } from './cff-charstring';
import { cidKeyedTable, SQUARE, TRIANGLE } from './test-support/synthetic-cid-font';

const CHAR_STRINGS = 17;
/** The program of `glyph` in a table. */
const programOf = (table: Uint8Array, glyph: number) => {
	const entries = dictEntries(readTopDict(table)!.dict);
	const at = entries.find((entry) => entry.operator === CHAR_STRINGS)!.operands[0]!;
	return [...readIndex(table, at)!.object(glyph)!];
};

describe('CID-keyed CFF', () => {
	it('gives each glyph the CID of the charset, in every charset format', () => {
		const cids = (charset: number[], glyphs = 4) => [
			...(readCidKeyedCff(cidKeyedTable(glyphs, { charset }), glyphs)?.cids ?? []),
		];
		expect(cids([0, 0, 20, 0, 40, 0, 41])).toEqual([0, 20, 40, 41]);
		expect(cids([1, 0, 20, 0, 1, 0, 1])).toEqual([0, 20, 256, 257]);
		expect(cids([2, 0, 20, 0, 0, 0, 40, 1, 0])).toEqual([0, 20, 40, 41]);
		// Two glyphs of one CID, and a charset that ends early.
		expect(cids([0, 0, 20, 0, 20, 0, 41])).toEqual([]);
		expect(cids([9])).toEqual([]);
	});

	it('reads the character collection', () => {
		expect(readCidKeyedCff(cidKeyedTable(4), 4)?.systemInfo).toEqual({
			registry: 'Adobe',
			ordering: 'Japan1',
			supplement: 6,
		});
		// A name that would end the PDF string it is written in names no collection.
		expect(
			readCidKeyedCff(cidKeyedTable(4, { ordering: 'x) /Evil (' }), 4)?.systemInfo.ordering,
		).toBe('Identity');
	});

	it('writes the glyphs used under their own CIDs, without subroutines', () => {
		const table = readCidKeyedCff(cidKeyedTable(4), 4)!.subset([2])!;
		expect(cffKeying(table)).toBe('cid');
		const subset = readCidKeyedCff(table, 2)!;
		expect([...subset.cids]).toEqual([0, 40]);
		expect(subset.systemInfo.ordering).toBe('Japan1');
		expect(programOf(table, 1)).toEqual(TRIANGLE);
		expect(readCidKeyedCff(table, 3)).toBeUndefined();
		// Ordered by CID, each glyph once, and a subset can be cut again.
		const both = readCidKeyedCff(cidKeyedTable(4), 4)!.subset([2, 1, 2, 99])!;
		expect([...readCidKeyedCff(both, 3)!.cids]).toEqual([0, 20, 40]);
		expect(programOf(both, 1)).toEqual(SQUARE);
		expect([...readCidKeyedCff(both, 3)!.subset([2])!]).toEqual([...table]);
	});

	it('refuses every truncation of a table without reading past it', () => {
		const table = cidKeyedTable(4);
		for (let length = 0; length < table.length; length++) {
			const cut = table.slice(0, length);
			expect(() => readCidKeyedCff(cut, 4)?.subset([1, 2])).not.toThrow();
		}
		expect(readCidKeyedCff(table.slice(0, table.length - 40), 4)?.subset([1, 2])).toBeUndefined();
	});

	it('refuses a program that calls itself, multiplies or computes', () => {
		const index = (...objects: number[][]) => ({
			count: objects.length,
			end: 0,
			object: (at: number) => objects[at] && Uint8Array.from(objects[at]!),
		});
		const inline = (program: number[], local = index()) =>
			inlineSubroutines(Uint8Array.from(program), local, undefined);
		const call = [32, 10]; // -107 callsubr
		expect(inline(call, index(call))).toBeUndefined();
		const wide = Array.from({ length: 60 }, () => [33, 10]).flat();
		const nested = index(call, [...wide, 11]);
		nested.object = (at) => (at === 1 ? Uint8Array.from([...wide, 11]) : undefined);
		expect(inline(wide, nested)).toBeUndefined();
		expect(inline([140, 141, 12, 10, 14])).toBeUndefined();
		expect(inline([140, 140, 21])).toBeUndefined();
		expect([...inline([140, 140, 21, 14])!]).toEqual([140, 140, 21, 14]);
	});
});
