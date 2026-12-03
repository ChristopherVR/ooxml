import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { PdfDocument } from '../../pdf/document';
import { loadDocx } from '../index';
import { referenceFonts } from './__fixtures__/word-reference/reference';
import { pdfGlyphLines } from './__fixtures__/word-sizes/pdf-glyphs';
import { exportDocxPdf } from './index';

const fonts = referenceFonts();
const rows = (...numbers: number[]) => numbers.map((number) => `Row ${number}`);
const paragraphs = (first: number, last: number) =>
	Array.from(
		{ length: last - first + 1 },
		(_, index) => `P${String(first + index).padStart(2, '0')}`,
	);
const cases = [
	{
		name: 'keepnext-before-table',
		pages: [
			paragraphs(1, 42),
			[...paragraphs(43, 44), ...rows(1, 2, 3, 4, 5, 6), ...paragraphs(45, 74)],
		],
	},
	{
		name: 'table-rows-keepnext-control',
		pages: [paragraphs(1, 44), [...rows(1, 2, 3, 4, 5, 6), ...paragraphs(45, 74)]],
	},
	{
		name: 'table-keepnext-chain-compat11',
		pages: [
			[...paragraphs(1, 44), ...rows(1, 2, 3, 4)],
			[...rows(5, 6), ...paragraphs(45, 74)],
		],
	},
	{
		name: 'table-keepnext-chain-compat15-control',
		pages: [paragraphs(1, 44), [...rows(1, 2, 3, 4, 5, 6), ...paragraphs(45, 74)]],
	},
	{
		name: 'table-keepnext-long-chain-after',
		pages: [
			paragraphs(1, 44),
			[...rows(1, 2, 3, 4, 5, 6), ...paragraphs(45, 86)],
			paragraphs(87, 124),
		],
	},
	{
		name: 'table-keepnext-short-chain-after-control',
		pages: [paragraphs(1, 44), [...rows(1, 2, 3, 4, 5, 6), ...paragraphs(45, 84)]],
	},
];

it.each(cases)('matches Word pagination for $name (#653, #655, #656)', async ({ name, pages }) => {
	const source = await readFile(
		new URL(`./__fixtures__/keepnext-tables/${name}.docx`, import.meta.url),
	);
	const { model } = await loadDocx(new Uint8Array(source));
	const { bytes } = await exportDocxPdf(model, { fonts });
	const pdf = await PdfDocument.open(bytes);
	const actual: string[][] = pdf.pages.map(() => []);
	for (const { page, text } of await pdfGlyphLines(bytes)) {
		const paragraph = /^P\d+/u.exec(text)?.[0];
		const row = /^Row(\d+)cell1/u.exec(text)?.[1];
		if (paragraph) actual[page]?.push(paragraph);
		else if (row) actual[page]?.push(`Row ${row}`);
	}
	expect(actual).toEqual(pages);
});
