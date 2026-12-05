import { readRecords } from '../../../xlsx/xlsb/records';
import { readSheet } from '../../../xlsx/xlsb/sheet';
import { decodeFormula } from '../../../xlsx/xlsb/formula';
import type { SecurityCase } from '../case';

const refusal = (run: () => unknown): string => {
	try {
		run();
		return 'read';
	} catch (error) {
		return (error as { code?: string }).code ?? 'thrown';
	}
};

export const cases: readonly SecurityCase[] = [
	{
		name: 'an .xlsb record whose length runs past its part is refused, not read or allocated',
		limits: { ms: 2000, heapMb: 128 },
		run() {
			// A cell record declaring 0x0FFFFFFF bytes (the largest four-byte size) in a 16-byte part.
			const bytes = new Uint8Array([0x07, 0xff, 0xff, 0xff, 0x7f, ...new Array(11).fill(0)]);
			return {
				records: refusal(() => readRecords(bytes, 'xl/worksheets/sheet1.bin', 5_000_000)),
				sheet: refusal(() =>
					readSheet(bytes, 'S', 1, {
						part: 'xl/worksheets/sheet1.bin',
						maxRecords: 5_000_000,
						strings: [],
						fonts: [],
						styleOf: () => 0,
						formulas: {
							sheetPrefix: () => undefined,
							name: () => undefined,
							nameX: () => undefined,
						},
						relTarget: () => undefined,
					}),
				),
			};
		},
		expected: { records: 'corrupt', sheet: 'corrupt' },
	},
	{
		name: 'a part of tiny .xlsb records stops at the element limit',
		limits: { ms: 5000, heapMb: 256 },
		run() {
			// Two million empty records (two bytes each) against a limit of one million.
			const bytes = new Uint8Array(4_000_000).fill(0).map((_, i) => (i % 2 ? 0 : 1));
			return refusal(() => readRecords(bytes, 'xl/worksheets/sheet1.bin', 1_000_000));
		},
		expected: 'workbook-too-large',
	},
	{
		name: 'an .xlsb array constant cannot declare more values than its data holds',
		limits: { ms: 2000, heapMb: 128 },
		run() {
			// PtgArray with a 1,048,576 x 16,384 constant declared in eight bytes of extra data.
			const rgce = new Uint8Array([0x60, ...new Array(14).fill(0)]);
			const extra = new Uint8Array([0, 0, 0x10, 0, 0, 0x40, 0, 0]);
			const context = {
				sheetPrefix: () => undefined,
				name: () => undefined,
				nameX: () => undefined,
			};
			return decodeFormula(rgce, extra, context) ?? 'refused';
		},
		expected: 'refused',
	},
];
