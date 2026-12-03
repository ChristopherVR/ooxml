import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { openPdf } from '../../pdf';
import { exportDocxPdf } from './index';
import { referenceFonts } from './__fixtures__/word-reference/reference';

async function pagesOf(name: string) {
	const source = await readFile(
		new URL(`../layout/fixtures/issues-676-679/${name}.docx`, import.meta.url),
	);
	const { model } = await loadDocx(new Uint8Array(source));
	const { bytes } = await exportDocxPdf(model, { fonts: referenceFonts() });
	const pdf = await openPdf(bytes);
	return Promise.all(
		Array.from({ length: pdf.pageCount }, async (_, index) => {
			const { spans } = await pdf.page(index);
			const lines = new Map<string, { text: string; y: number }>();
			for (const span of spans) {
				const key = `${span.element}:${span.y}`;
				const line = lines.get(key);
				if (line) line.text += span.text;
				else lines.set(key, { text: span.text, y: span.y });
			}
			return [...lines.values()].map(({ text, y }) => ({ text: text.trimEnd(), y }));
		}),
	);
}

it.each([
	['table-keepnext-chain-fits-with-last-row', 'T'],
	['table-keepnext-chain-longer-than-page-control', 'T'],
	['table-compat15-long-chain-after-control', 'Table'],
])('starts P45 on page two directly after the whole table in %s (#676)', async (name, table) => {
	const pages = await pagesOf(name);
	expect(pages[0]?.some(({ text }) => text === `${table} row 1 cell 1`)).toBe(false);
	const spans = pages[1] ?? [];
	expect(spans).toEqual(
		expect.arrayContaining([
			expect.objectContaining({ text: `${table} row 1 cell 1`, y: expect.closeTo(82.6, 0) }),
			expect.objectContaining({ text: `${table} row 6 cell 1`, y: expect.closeTo(172.6, 0) }),
			expect.objectContaining({
				text: expect.stringMatching(/^P45\b/u),
				y: expect.closeTo(190.6, 0),
			}),
		]),
	);
});

it.each([
	['two-tables-long-chain', 0],
	['two-tables-short-chain-control', 1],
] as const)('places the first table on the native page in %s (#677)', async (name, index) => {
	const pages = await pagesOf(name);
	const spans = pages[index] ?? [];
	expect(spans).toEqual(
		expect.arrayContaining([
			expect.objectContaining({ text: 'A row 1 cell 1' }),
			expect.objectContaining({ text: expect.stringMatching(/^P37\b/u) }),
		]),
	);
	expect(pages[1]).toEqual(
		expect.arrayContaining([expect.objectContaining({ text: 'B row 1 cell 1' })]),
	);
});

it('continues the paragraph chain below the last split-table row in compatibility mode 11 (#678)', async () => {
	const pages = await pagesOf('table-split-compat11-long-chain-after');
	expect(pages).toHaveLength(3);
	expect(pages[1]).toEqual(
		expect.arrayContaining([
			expect.objectContaining({ text: 'Table row 6 cell 1', y: expect.closeTo(100.6, 0) }),
			expect.objectContaining({
				text: expect.stringMatching(/^P45\b/u),
				y: expect.closeTo(118.6, 0),
			}),
		]),
	);
});

it.each([
	['table-split-compat11-chain-after', 3],
	['table-split-compat11-short-chain-after-control', 3],
] as const)(
	'continues a chain that fits a page below the split table in %s (#692)',
	async (name, pageCount) => {
		const pages = await pagesOf(name);
		expect(pages).toHaveLength(pageCount);
		expect(pages[1]).toEqual(
			expect.arrayContaining([
				// The export keeps Word's trailing paragraph space, so match the visible text.
				expect.objectContaining({
					text: expect.stringMatching(/^Table row 6 cell 1 ?$/u),
					y: expect.closeTo(100.6, 0),
				}),
				expect.objectContaining({
					text: expect.stringMatching(/^P45\b/u),
					y: expect.closeTo(118.6, 0),
				}),
			]),
		);
	},
);

it.each([
	['vmerge-space-before-page-top', 1, 114.7, 153.3],
	['vmerge-no-space-before-control', 1, 114.7, 147.0],
	['vmerge-space-before-mid-page-control', 0, 630.6, 669.1],
] as const)(
	'allocates space across the merged rows in %s (#679)',
	async (name, index, third, fourth) => {
		const pages = await pagesOf(name);
		const spans = pages[index] ?? [];
		expect(spans.find(({ text }) => text === 'Row 3 line 1')?.y).toBeCloseTo(third, 0);
		const actualFourth = spans.find(({ text }) => text === 'Row 4 line 1')?.y ?? Infinity;
		expect(Math.abs(actualFourth - fourth)).toBeLessThan(0.6);
	},
);
