import { describe, expect, it } from 'vitest';
import { decodeFormula, expReference, type FormulaContext } from './formula';
import { chars, f64, u16, u32 } from './records-fixtures';

const context: FormulaContext = {
	sheetPrefix: (ixti) => ['Data', "'My Sheet'", 'Jan:Mar'][ixti],
	name: (index) => ['_xlfn.XLOOKUP', 'Totals', '_xlfn.SINGLE'][index - 1],
	nameX: (ixti, index) => (ixti === 0 ? ['Ext'][index - 1] : undefined),
};

const decode = (rgce: number[], extra: number[] = [], base?: { row: number; col: number }) =>
	decodeFormula(new Uint8Array(rgce), new Uint8Array(extra), context, base);

/** A `PtgRef` (value class) to row and column with the relative flags. */
const ref = (row: number, col: number, rowRel = true, colRel = true) => [
	0x44,
	...u32(row),
	...u16(col | (rowRel ? 0x8000 : 0) | (colRel ? 0x4000 : 0)),
];
const int = (value: number) => [0x1e, ...u16(value)];
const str = (text: string) => [0x17, ...u16(text.length), ...chars(text)];

describe('decodeFormula', () => {
	it('decodes operators with their precedence as stored', () => {
		// -$B$2^2+50%
		expect(
			decode([...ref(1, 1, false, false), 0x13, ...int(2), 0x07, ...int(50), 0x14, 0x03]),
		).toBe('-$B$2^2+50%');
		expect(decode([...ref(0, 0), ...ref(0, 1), 0x15, 0x03])).toBe('A1+(B1)');
		expect(decode([...str('a"b'), ...str('c'), 0x08])).toBe('"a""b"&"c"');
		expect(decode([0x1f, ...f64(1.5e300), 0x1d, 1, 0x1c, 0x07, 0x10, 0x10])).toBe(
			'1.5E+300,TRUE,#DIV/0!',
		);
	});

	it('decodes whole rows and columns and 3D references', () => {
		const area = (r1: number, r2: number, c1: number, c2: number) => [
			0x25,
			...u32(r1),
			...u32(r2),
			...u16(c1),
			...u16(c2),
		];
		expect(decode(area(0, 1048575, 0x4001, 0x4002))).toBe('B:C');
		expect(decode(area(1, 1, 0x8000, 0xbfff))).toBe('2:2');
		expect(decode([0x3a, ...u16(1), ...u32(0), ...u16(0xc000)])).toBe("'My Sheet'!A1");
		expect(decode([0x3b, ...u16(2), ...u32(0), ...u32(2), ...u16(0), ...u16(0)])).toBe(
			'Jan:Mar!$A$1:$A$3',
		);
		expect(decode([0x3c, ...u16(0), ...u32(0), ...u16(0)])).toBe('Data!#REF!');
		expect(decode([0x2a, ...u32(0), ...u16(0)])).toBe('#REF!');
	});

	it('resolves relative references of shared formulas from the cell', () => {
		// PtgRefN one row up, same column (column offset 0, row offset -1).
		const refN = [0x4c, ...u32(-1 >>> 0), ...u16(0xc000)];
		expect(decode(refN, [], { row: 4, col: 2 })).toBe('C4');
		// Column offset -1 (14-bit two's complement).
		expect(decode([0x4c, ...u32(0), ...u16(0xc000 | 0x3fff)], [], { row: 0, col: 3 })).toBe('C1');
	});

	it('decodes functions, attributes and names', () => {
		// IFERROR(VLOOKUP("x",A1:A1,1,FALSE),-1) with the IF-error and goto attributes.
		const lookup = [
			...str('x'),
			0x25,
			...u32(0),
			...u32(0),
			...u16(0xc000),
			...u16(0xc000),
			...int(1),
			0x1d,
			0,
			0x42,
			4,
			...u16(102),
			0x19,
			0x80,
			...u16(9),
			0x1f,
			...f64(-1),
			0x19,
			0x08,
			...u16(2),
			0x41,
			...u16(480),
		];
		expect(decode(lookup)).toBe('IFERROR(VLOOKUP("x",A1:A1,1,FALSE),-1)');
		// SUM through the sum attribute, ROUND with a space before its second argument.
		expect(decode([...ref(0, 0), 0x19, 0x10, ...u16(0)])).toBe('SUM(A1)');
		expect(decode([...ref(0, 0), 0x19, 0x40, 0, 1, ...int(2), 0x41, ...u16(27)])).toBe(
			'ROUND(A1, 2)',
		);
		// A future function stored as a call to its `_xlfn.` name, with a missing argument.
		expect(decode([0x23, ...u32(1), ...int(1), 0x16, 0x42, 3, ...u16(255)])).toBe(
			'_xlfn.XLOOKUP(1,)',
		);
		expect(decode([0x23, ...u32(2)])).toBe('Totals');
		expect(decode([0x39, ...u16(0), ...u32(1)])).toBe('Ext');
		expect(decode([0x39, ...u16(1), ...u32(1)])).toBeUndefined();
		// CHOOSE with its jump table.
		const choose = [
			...int(1),
			0x19,
			0x04,
			...u16(1),
			...u16(4),
			...u16(9),
			...str('a'),
			0x42,
			2,
			...u16(100),
		];
		expect(decode(choose)).toBe('CHOOSE(1,"a")');
	});

	it('reads array constants from the extra data', () => {
		const extra = [
			...u32(2),
			...u32(2),
			0x01,
			...u16(1),
			...chars('a'),
			0x02,
			1,
			0x04,
			0x2a,
			0,
			0,
			0,
			0x00,
			...f64(1.5),
		];
		expect(decode([0x60, ...new Array(14).fill(0)], extra)).toBe('{"a",TRUE;#N/A,1.5}');
		// A declared size larger than the data is refused, not expanded.
		expect(decode([0x60, ...new Array(14).fill(0)], [...u32(100000), ...u32(100000)])).toBe(
			undefined,
		);
	});

	it('skips the memory-area wrapper and its cached ranges', () => {
		const inner = [0x25, ...u32(0), ...u32(1), ...u16(0xc000), ...u16(0xc000)];
		const mem = [0x26, ...u32(0), ...u16(inner.length), ...inner];
		const extra = [...u32(1), ...u32(0), ...u32(1), ...u32(0), ...u32(0)];
		expect(decode([...mem, 0x15], extra)).toBe('(A1:A2)');
	});

	it('returns undefined for tokens it cannot represent', () => {
		// A structured reference (PtgList) and a data table (PtgTbl).
		expect(decode([0x18, 0x19, ...new Array(12).fill(0)])).toBeUndefined();
		expect(decode([0x02, ...u32(0)])).toBeUndefined();
		expect(decode([0x41, ...u16(9999)])).toBeUndefined();
		expect(decode([0x03])).toBeUndefined();
		expect(decode([0x44, 1, 2])).toBeUndefined();
	});

	it('refuses text longer than an Excel formula can be', () => {
		const long = str('x'.repeat(30000));
		expect(decode([...long, ...long, 0x08])).toBeUndefined();
	});
});

describe('expReference', () => {
	it('reads the anchor row and the column from the extra data', () => {
		expect(expReference(new Uint8Array([0x01, ...u32(5)]), new Uint8Array(u32(3)))).toEqual({
			row: 5,
			col: 3,
		});
		expect(expReference(new Uint8Array([...int(1), 0, 0]), new Uint8Array())).toBeUndefined();
	});
});
