import { describe, expect, it } from 'vitest';
import { isWorkbookTooLargeError } from '../read/limits';
import { Cursor, readRecords, XlsbError } from './records';
import { rkNumber } from './sheet';
import { readRichStr } from './strings';
import { readFont, toColor } from './styles';
import { chars, part, record, u16, u32, u8, wide } from './records-fixtures';

describe('readRecords', () => {
	it('reads one- and two-byte types and multi-byte sizes', () => {
		const big = new Array(300).fill(7);
		const records = readRecords(part(record(0, [1, 2]), record(637, big)), 'p', 10);
		expect(records.map((r) => [r.type, r.data.length])).toEqual([
			[0, 2],
			[637, 300],
		]);
		expect(records[1]!.data[299]).toBe(7);
	});

	it('refuses a record longer than its part', () => {
		// Type 0, size 0x0FFFFFFF (four size bytes), two data bytes.
		const bytes = new Uint8Array([0, 0xff, 0xff, 0xff, 0x7f, 1, 2]);
		expect(() => readRecords(bytes, 'xl/worksheets/sheet1.bin', 10)).toThrow(XlsbError);
		expect(() => readRecords(bytes, 'xl/worksheets/sheet1.bin', 10)).toThrow(
			/record longer than its part in xl\/worksheets\/sheet1\.bin/,
		);
	});

	it('refuses truncated headers and five-byte sizes', () => {
		expect(() => readRecords(new Uint8Array([0x80]), 'p', 10)).toThrow(/truncated record type/);
		expect(() => readRecords(new Uint8Array([1]), 'p', 10)).toThrow(/truncated record size/);
		expect(() => readRecords(new Uint8Array([1, 0x80, 0x80, 0x80, 0x80, 0]), 'p', 10)).toThrow(
			/longer than four bytes/,
		);
	});

	it('holds the record count to the element limit', () => {
		const bytes = part(...Array.from({ length: 5 }, () => record(1)));
		expect(readRecords(bytes, 'p', 5)).toHaveLength(5);
		const error = (() => {
			try {
				readRecords(bytes, 'p', 4);
			} catch (caught) {
				return caught;
			}
		})();
		expect(isWorkbookTooLargeError(error)).toBe(true);
		expect((error as { limit: string }).limit).toBe('maxXmlElements');
	});
});

describe('Cursor', () => {
	it('reads strings and throws past the end', () => {
		const cursor = new Cursor(new Uint8Array([...wide('Hé'), ...u32(0xffffffff)]), 'p');
		expect(cursor.wide()).toBe('Hé');
		expect(cursor.nullableWide()).toBeUndefined();
		expect(() => cursor.u8()).toThrow(/shorter than its contents/);
	});

	it('refuses a string longer than its record', () => {
		const cursor = new Cursor(new Uint8Array([...u32(1_000_000), ...chars('ab')]), 'p');
		expect(() => cursor.wide()).toThrow(XlsbError);
	});

	it('reads colours of every kind', () => {
		const color = (bytes: number[]) => toColor(new Cursor(new Uint8Array(bytes), 'p').color());
		expect(color([0x05, 0xff, 0, 0, 0x00, 0xb0, 0x50, 0xff])).toEqual({ rgb: 'FF00B050' });
		expect(color([0x07, 4, ...u16(-8191), 0, 0, 0, 0xff])).toEqual({
			theme: 4,
			tint: -8191 / 32767,
		});
		expect(color([0x03, 64, 0, 0, 0, 0, 0, 0xff])).toEqual({ indexed: 64 });
		expect(color([0x00, 0, 0, 0, 0, 0, 0, 0])).toBeUndefined();
	});
});

describe('rkNumber', () => {
	it('decodes integers, doubles and hundredths', () => {
		expect(rkNumber(0x40080000)).toBe(3);
		expect(rkNumber((-5 << 2) | 0x02)).toBe(-5);
		expect(rkNumber((12345 << 2) | 0x03)).toBe(123.45);
		expect(rkNumber(0x3ff00000 | 0x01)).toBe(0.01);
	});
});

describe('readRichStr', () => {
	const font = { name: 'Arial', size: 10, italic: true };
	it('splits runs at their start and keeps text before the first run plain', () => {
		const data = [
			...u8(1),
			...wide('Rich and runs'),
			...u32(2),
			...u16(4),
			...u16(0),
			...u16(9),
			...u16(1),
		];
		const value = readRichStr(new Cursor(new Uint8Array(data), 'p'), [{ name: 'A' }, font]);
		expect(value.text).toBe('Rich and runs');
		expect(value.runs).toEqual([
			{ text: 'Rich' },
			{ text: ' and ', font: { name: 'A' } },
			{ text: 'runs', font },
		]);
	});

	it('marks phonetic data and refuses a forged run count', () => {
		const phonetic = readRichStr(new Cursor(new Uint8Array([2, ...wide('x')]), 'p'), []);
		// The flag promises phonetic guides the record does not hold: reported as lost, not invented.
		expect(phonetic).toEqual({ text: 'x', phoneticLoss: true });
		const forged = new Cursor(new Uint8Array([1, ...wide('x'), ...u32(0x7fffffff)]), 'p');
		expect(() => readRichStr(forged, [])).toThrow(XlsbError);
	});
});

describe('readFont', () => {
	it('reads size, weight, styles, underline, script, colour and scheme', () => {
		const data = [
			...u16(280),
			...u16(0x0a),
			...u16(700),
			...u16(2),
			0x22,
			2,
			0,
			0,
			0x07,
			1,
			0,
			0,
			0,
			0,
			0,
			0xff,
			1,
			...wide('Cambria'),
		];
		expect(readFont(new Cursor(new Uint8Array(data), 'p'))).toEqual({
			name: 'Cambria',
			size: 14,
			bold: true,
			italic: true,
			strike: true,
			underline: 'doubleAccounting',
			vertAlign: 'subscript',
			family: 2,
			color: { theme: 1 },
			scheme: 'major',
		});
	});
});
