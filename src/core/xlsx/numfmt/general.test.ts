import { describe, expect, it } from 'vitest';
import { fitGeneral, formatGeneral } from './general';

// Recorded from Excel 16: TEXT/Range.Text of a General cell wide enough for 11 characters.
describe('formatGeneral', () => {
	it.each([
		[0, '0'],
		[0.1 + 0.2, '0.3'],
		[1 / 3, '0.333333333'],
		[-2 / 3, '-0.666666667'],
		[12345678901, '12345678901'],
		[-12345678901, '-12345678901'],
		[123456789012, '1.23457E+11'],
		[99999999999.5, '1E+11'],
		[1234567890.12345, '1234567890'],
		[0.00001, '0.00001'],
		[1e-9, '0.000000001'],
		[1e-10, '1E-10'],
		[1.23456789e-5, '1.23457E-05'],
		[0.000123456789, '0.000123457'],
		[0.0009999999999, '0.001'],
		[1e100, '1E+100'],
		[-1.5e-300, '-1.5E-300'],
	])('%d -> %s', (value, expected) => {
		expect(formatGeneral(value)).toBe(expected);
	});
});

describe('formatGeneral whole-number fast path', () => {
	it('matches the digit path for whole numbers around the width limit', () => {
		const cases: [number, string][] = [
			[0, '0'],
			[-0, '0'],
			[7, '7'],
			[-42, '-42'],
			[99999999999, '99999999999'],
			[-99999999999, '-99999999999'],
			[100000000000, '1E+11'],
			[123456789012, '1.23457E+11'],
		];
		for (const [value, text] of cases) expect(formatGeneral(value)).toBe(text);
	});
});

// Recorded from Excel 16's PDF export: General cells in Calibri 11 columns 2 to 11 characters wide.
describe('fitGeneral', () => {
	it.each([
		[48.06425, ['48', '48', '48.1', '48.06', '48.064', '48.0643', '48.06425']],
		[
			47.4775393,
			['47', '47', '47.5', '47.48', '47.478', '47.4775', '47.47754', '47.477539', '47.4775393'],
		],
		[-0.178402, ['-0', '-0', '-0.2', '-0.18', '-0.178', '-0.1784', '-0.1784', '-0.178402']],
		[
			1234.5678901,
			[
				undefined,
				undefined,
				'1235',
				'1235',
				'1234.6',
				'1234.57',
				'1234.568',
				'1234.5679',
				'1234.56789',
			],
		],
		[
			0.000012345,
			[
				'0',
				'0',
				'0',
				'1E-05',
				'1E-05',
				'1.2E-05',
				'1.23E-05',
				'1.235E-05',
				'1.2345E-05',
				'0.000012345',
			],
		],
		[
			123456789012,
			[
				undefined,
				undefined,
				undefined,
				'1E+11',
				'1E+11',
				'1.2E+11',
				'1.23E+11',
				'1.235E+11',
				'1.2346E+11',
				'1.23457E+11',
			],
		],
		[2.5, ['3', '2.5']],
	] as const)('%d from 2 characters up', (value, texts) => {
		expect(texts.map((_, index) => fitGeneral(value, index + 2))).toEqual(texts);
	});
});
