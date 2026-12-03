import { loadFlatOds } from '../../../xlsx/ods/read';
import type { SecurityCase } from '../case';

const encoder = new TextEncoder();
const flat = (body: string): Uint8Array =>
	encoder.encode(
		`<?xml version="1.0"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document>`,
	);

export const cases: readonly SecurityCase[] = [
	{
		name: 'repeated rows and columns in an .ods cannot expand past the cell budget',
		limits: { ms: 5000, heapMb: 512 },
		run() {
			// One valued cell repeated a billion times in both directions would be 10^18 cells.
			const cell =
				'<table:table-cell office:value-type="float" office:value="1" table:number-columns-repeated="1000000000"/>';
			const book = loadFlatOds(
				flat(
					`<table:table table:name="Bomb"><table:table-row table:number-rows-repeated="1000000000">${cell}</table:table-row></table:table>`,
				),
			);
			let cells = 0;
			for (const row of book.sheets[0]!.rows.values()) cells += row.size;
			return { bounded: cells <= 2_000_001, warned: book.warnings.length > 0 };
		},
		expected: { bounded: true, warned: true },
	},
	{
		name: 'formatting-only cells repeated in an .ods stay within the empty-cell budget',
		limits: { ms: 5000, heapMb: 512 },
		run() {
			// 12,000 formatted empty cells per row, repeated a hundred thousand times.
			const styled =
				'<table:table-cell table:style-name="s" table:number-columns-repeated="4000"/>';
			const book = loadFlatOds(
				flat(
					`<table:table table:name="Bomb"><table:table-row table:number-rows-repeated="100000">${styled}${styled}${styled}</table:table-row></table:table>`,
				),
			);
			let cells = 0;
			for (const row of book.sheets[0]!.rows.values()) cells += row.size;
			return { bounded: cells <= 500_000 };
		},
		expected: { bounded: true },
	},
	{
		name: 'text spaces repeated in an .ods cell stop at the size of an Excel cell',
		limits: { ms: 5000, heapMb: 256 },
		run() {
			const spaces = '<text:s text:c="4096"/>'.repeat(5000);
			const book = loadFlatOds(
				flat(
					`<table:table table:name="T"><table:table-row><table:table-cell office:value-type="string"><text:p>${spaces}</text:p></table:table-cell></table:table-row></table:table>`,
				),
			);
			const value = book.sheets[0]!.rows.get(0)?.get(0)?.value;
			return { length: typeof value === 'string' ? value.length : -1 };
		},
		expected: { length: 32767 },
	},
];
