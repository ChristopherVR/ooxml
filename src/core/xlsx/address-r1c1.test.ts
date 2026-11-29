import { describe, expect, it } from 'vitest';
import { columnIndex, columnLabel, MAX_COL, MAX_ROW, parseAddress } from './address';
import { parseR1C1Range } from './address-r1c1';

describe('parseR1C1Range', () => {
	it('normalizes relative cell ranges and case', () => {
		expect(parseR1C1Range('r[+1]c[1]:r[-1]c[-1]', { row: 1, col: 1 })).toEqual({
			start: { row: 0, col: 0 },
			end: { row: 2, col: 2 },
		});
	});

	it('normalizes whole-axis ranges without materializing their cells', () => {
		expect(parseR1C1Range('R3:R1', { row: 0, col: 0 })).toEqual({
			start: { row: 0, col: 0 },
			end: { row: 2, col: MAX_COL },
		});
		expect(parseR1C1Range('C3:C1', { row: 0, col: 0 })).toEqual({
			start: { row: 0, col: 0 },
			end: { row: MAX_ROW, col: 2 },
		});
	});

	it('wraps relative coordinates independently in each dimension', () => {
		expect(parseR1C1Range('R[-1]C[1]', { row: 0, col: MAX_COL })).toEqual({
			start: { row: MAX_ROW, col: 0 },
			end: { row: MAX_ROW, col: 0 },
		});
	});

	it('rejects invalid base addresses and malformed endpoints', () => {
		for (const base of [
			{ row: NaN, col: 0 },
			{ row: 0.5, col: 0 },
			{ row: 0, col: MAX_COL + 1 },
		])
			expect(parseR1C1Range('RC', base)).toBeUndefined();
		for (const text of ['R1:C1', 'R1C1:R2', 'RC:RC:RC', 'R[]C', 'C[16384]', 'R1048577C1'])
			expect(parseR1C1Range(text, { row: 0, col: 0 })).toBeUndefined();
	});
});

describe('address fast paths', () => {
	it('parses A1, $A$1, whitespace and grid boundary coordinates', () => {
		expect(parseAddress('A1')).toEqual({ row: 0, col: 0 });
		expect(parseAddress('  $a$1  ')).toEqual({ row: 0, col: 0 });
		expect(parseAddress('XFD1048576')).toEqual({ row: MAX_ROW, col: MAX_COL });
		expect(parseAddress('$XFD$1048576')).toEqual({ row: MAX_ROW, col: MAX_COL });
		expect(columnLabel(0)).toBe('A');
		expect(columnLabel(26)).toBe('AA');
		expect(columnLabel(MAX_COL)).toBe('XFD');
		expect(columnIndex('a')).toBe(0);
		expect(columnIndex('XFD')).toBe(MAX_COL);
	});

	it('rejects malformed or out-of-grid addresses and column labels', () => {
		for (const bad of ['', '   ', 'A0', 'A1048577', 'XFE1', 'AAAA1', '1A', 'A$1$2', 'A1B', '$1'])
			expect(parseAddress(bad)).toBeUndefined();
		for (const bad of ['', 'AAAA', '1', 'A1', 'A_']) expect(columnIndex(bad)).toBe(-1);
	});
});
