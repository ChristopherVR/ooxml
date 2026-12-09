// @vitest-environment node
import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, type FormField, type TextRun } from '../index';
import { createFakeMeasurer, createPageStories, layoutDocumentModel } from '../layout/index';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { openPdf } from '../../pdf/index';
import { pageLines } from '../pdf-import/lines';
import { exportDocxPdf } from './index';
import { createFontFileMeasurer } from './font-measurer';
import { referenceFonts } from './__fixtures__/word-reference/reference';
import { pdfGlyphLines } from './__fixtures__/word-sizes/pdf-glyphs';

const fonts = referenceFonts();
const measurer = createFontFileMeasurer(fonts);
const fixture = (name: string) =>
	loadDocx(readFileSync(new URL('./__fixtures__/word-issues/' + name + '.docx', import.meta.url)));

async function exportFixture(name: string) {
	return exportDocxPdf((await fixture(name)).model, { fonts, taggedPdf: false });
}

function streams(bytes: Uint8Array) {
	const pdf = Buffer.from(bytes).toString('latin1');
	return [...pdf.matchAll(/<<([^]*?)>>\nstream\n/g)]
		.filter((m) => /\/Filter \/FlateDecode/.test(m[1]!) && !/\/Subtype|\/Length1/.test(m[1]!))
		.map((m) => {
			const start = m.index + m[0].length;
			const length = Number(/\/Length (\d+)/.exec(m[1]!)?.[1]);
			return inflateSync(bytes.subarray(start, start + length)).toString('latin1');
		})
		.join('\n');
}

describe('Word PDF export regressions', () => {
	it('keeps line breaks when a host measures its own glyph fallback', async () => {
		const model = createDocument();
		model.page = { ...model.page, width: 225 };
		model.blocks = [
			{ type: 'paragraph', id: 'p', runs: [{ text: 'A Ω B', fontFamily: 'Host Text' }] },
		];
		const metrics = {
			...createFakeMeasurer(),
			handlesGlyphFallback: true,
			widthOf: (text: string, { family }: { family: string }) =>
				text.length * (family === 'Host Text' ? 6 : 160),
		};
		const sources = [
			{ family: 'Host Text', data: syntheticTrueType() },
			{ family: 'PDF Symbols', data: syntheticTrueType([[0x03a9, 1]]) },
		];
		const { bytes } = await exportDocxPdf(model, { fonts: sources, measurer: metrics });
		expect((await pdfGlyphLines(bytes)).map((line) => line.text)).toEqual(['AΩB']);
		const withPdfFallback = await exportDocxPdf(model, {
			fonts: sources,
			measurer: { ...metrics, handlesGlyphFallback: false },
		});
		expect((await pdfGlyphLines(withPdfFallback.bytes)).length).toBeGreaterThan(1);
	});

	it('exports legacy checkboxes as drawings with their fixed and automatic dimensions', async () => {
		const field = (name: string, checkBox: NonNullable<FormField['checkBox']>): TextRun[] => [
			{
				text: '',
				fieldChar: 'begin',
				formField: { kind: 'checkbox', name, checkBox },
				fontSize: 12,
			},
			// Word sizes an automatic box from its field code's formatting (R-case-cocher).
			{ text: '', fieldCode: ' FORMCHECKBOX ', fontSize: 12 },
			{ text: '', fieldChar: 'end' },
			{ text: ` ${name} ` },
		];
		const { bytes } = await exportDocxPdf({
			...createDocument(),
			blocks: [
				{
					type: 'paragraph',
					id: 'form',
					runs: [
						...field('Automatic', { default: false, sizeAuto: true }),
						...field('Fixed', { default: true, size: 36 }),
					],
				},
			],
		});
		const { spans, paths, rules } = await (await openPdf(bytes)).page(0);
		expect(
			spans
				.map(({ text }) => text)
				.join('')
				.trim(),
		).toBe('Automatic Fixed');
		// The boxes are outlines, as in Word: an unchecked box is not filled in, so each box reads
		// back as four stroked sides and no filled rectangle.
		expect(rules.filter(({ filled }) => filled)).toEqual([]);
		const sides = rules.filter(({ kind, stroked }) => kind === 'line' && stroked);
		expect(sides).toHaveLength(8);
		const heights = sides
			.filter(({ x0, x1 }) => Math.abs(x1 - x0) < 0.01)
			.map(({ y0, y1 }) => Math.round(y1 - y0))
			.sort((a, b) => a - b);
		expect(heights).toEqual([11, 11, 17, 17]);
		expect(paths?.length ?? 0).toBeGreaterThan(0);
	});

	it.each([
		['row-no-keepnext-control', 9],
		['row-keepnext-middle-paragraph', 9],
		['row-keepnext-from-second-paragraph', 1],
	] as const)('splits %s after the correct cell paragraph (#613)', async (name, boundary) => {
		const { bytes } = await exportFixture(name);
		const pdf = await openPdf(bytes);
		expect(pdf.pageCount).toBe(2);
		const first = await pdf.page(0);
		const second = await pdf.page(1);
		const cellLines = (page: typeof first) =>
			pageLines(page.index, page.spans).lines.flatMap(
				(line) => /^Cell line (\d+)/.exec(line.text)?.[1] ?? [],
			);
		const numbered = Array.from({ length: 12 }, (_, index) => String(index + 1));
		expect(cellLines(first)).toEqual(numbered.slice(0, boundary));
		expect(cellLines(second)).toEqual(numbered.slice(boundary));
		expect(second.spans.some((span) => span.text.trim() === 'P41')).toBe(true);
	});

	it('measures and embeds a supplied alternate font ahead of metric substitutes', async () => {
		const { model } = await fixture('altname-fallback');
		const file = fonts.find((face) => face.family === 'Liberation Serif')!;
		const { report } = await exportDocxPdf(model, {
			fonts: [...fonts, { family: 'Cambria', data: file.data }],
		});
		expect(report.fontMeasurement).toContainEqual({
			family: 'Muli',
			font: 'Cambria',
			source: 'altName',
		});
		expect(report.substitutedFonts).toContainEqual({ family: 'Muli', standardFont: 'Cambria' });
	});

	it('applies the fixed grid only to rows that request it', async () => {
		for (const [name, first] of [
			['tblprex-layout-fixed', 100],
			['fixed-second', 151.2],
		] as const) {
			const { model } = await fixture(name);
			const { pages } = layoutDocumentModel(model, measurer);
			const table = pages[0]?.columns[0]?.blocks.find((box) => box.kind === 'table');
			const cells = table?.rows.map((row) => row.geometry?.map((cell) => cell.xPx * 0.75));
			expect(cells?.[0]?.[1]).toBeCloseTo(first, 0);
			expect(cells?.[1]?.[1]).toBeCloseTo(100, 0);
			expect(cells?.[1]?.[2]).toBeCloseTo(353.6, 0);
		}
	});

	it('uses the emoji or text presentation face and advance', async () => {
		const { model } = await fixture('highlight');
		const base = { family: 'Base', data: syntheticTrueType([[65, 1]]) };
		const emoji = { family: 'Segoe UI Emoji', data: syntheticTrueType([[0x270d, 2]]) };
		const symbols = { family: 'Segoe UI Symbol', data: syntheticTrueType([[0x270d, 1]]) };
		for (const files of [
			[base, emoji, symbols],
			[symbols, base, emoji],
		]) {
			const metrics = createFontFileMeasurer(files);
			const { pages } = layoutDocumentModel(
				{
					...model,
					sections: [],
					blocks: [
						{
							type: 'paragraph',
							id: 'p',
							runs: [{ text: 'A✍✍️A', fontFamily: 'Base', fontSize: 15 }],
						},
					],
				},
				metrics,
				{ fontForGrapheme: metrics.files.glyphFallback.bind(metrics.files) },
			);
			const paragraph = pages[0]?.columns[0]?.blocks[0];
			expect(
				paragraph?.kind === 'paragraph' &&
					paragraph.lines[0]?.fragments.map(({ fontFamily, xPx, widthPx }) => [
						fontFamily,
						xPx,
						widthPx,
					]),
			).toEqual([
				['Base', 0, 12],
				['Segoe UI Symbol', 12, 12],
				['Segoe UI Emoji', 24, 14],
				['Base', 38, 12],
			]);
		}
	});

	it('paints one rectangle per highlight and uses white automatic text on dark run shading', async () => {
		const highlight = streams((await exportFixture('highlight')).bytes);
		expect(highlight.match(/ re\nf$/gm)).toHaveLength(2);
		const shading = streams((await exportFixture('run-shading')).bytes);
		expect(shading).toMatch(/1 g\nBT/);
		expect(shading).toMatch(/0 g\nBT/);
	});

	it('uses the complex-script face and size over the whole Latin run', async () => {
		const { model } = await fixture('run-cs');
		const { pages } = layoutDocumentModel(model, createFakeMeasurer());
		const first = pages[0]?.columns[0]?.blocks[0];
		expect(first?.kind === 'paragraph' && first.lines[0]?.fragments[0]).toMatchObject({
			fontFamily: 'Verdana',
			fontSizePt: 11,
			bold: false,
		});
	});

	it('puts mixed line spacing on the same device rows as the reference', async () => {
		const { bytes } = await exportFixture('baselines');
		const baselines = (await pdfGlyphLines(bytes)).map(({ y }) => y);
		expect(baselines).toHaveLength(40);
		for (const [index, expected] of [760.66, 746.5, 726.34, 704.62].entries())
			expect(Math.abs(baselines[index]! - expected)).toBeLessThanOrEqual(0.13);
	});

	it('preserves fractional float offsets and the paragraph origin before its leading space', async () => {
		const { model } = await fixture('text-box-offset');
		const page = layoutDocumentModel(model, measurer).pages[0];
		expect(page?.floats?.[1]?.xPx).not.toEqual(Math.round(page?.floats?.[1]?.xPx ?? 0));
		const headerOffsets = [];
		for (const suffix of ['-header', '-header-control', '']) {
			const { model } = await fixture('anchor-paragraph-spacing-before' + suffix);
			const { pages } = layoutDocumentModel(model, measurer);
			if (suffix)
				headerOffsets.push(
					createPageStories(model, pages, measurer)(0)[0]?.floats?.map(({ yPx }) => yPx),
				);
			else
				expect(pages[0]?.floats?.[0]?.yPx).toBeCloseTo(
					(100 * 4) / 3 + (pages[0]?.marginTopPx ?? 0),
				);
		}
		expect(headerOffsets[0]).toHaveLength(2);
		for (const [index, y] of (headerOffsets[0] ?? []).entries())
			expect(y).toBeCloseTo(headerOffsets[1]?.[index] ?? 0);
	});

	it('keeps minimum heights and spacing before in continued table cells', async () => {
		const height = await pdfGlyphLines((await exportFixture('row-min-height-split')).bytes);
		const tail = height.find((line) => line.text.includes('Tall10'));
		const next = height.find((line) => line.text.includes('Row3'));
		expect(tail?.page).toBe(1);
		expect(next?.page).toBe(1);
		expect((tail?.y ?? 0) - (next?.y ?? 0)).toBeCloseTo(80.4, 0);
		const spacing = await pdfGlyphLines((await exportFixture('split-row-spacing-before')).bytes);
		expect(spacing.find((line) => line.text.includes('Paragraph19'))).toMatchObject({ page: 1 });
		expect(spacing.find((line) => line.text.includes('Paragraph19'))?.y).toBeCloseTo(736.18, 0);
	});

	it('aligns cell strokes around the grid and includes horizontal strokes in automatic heights', async () => {
		const { model } = await fixture('borders');
		const { pages } = layoutDocumentModel(model, measurer);
		const table = pages[0]?.columns[0]?.blocks.find((block) => block.kind === 'table');
		const rows = table?.rows ?? [];
		expect(rows).toHaveLength(7);
		const center = (row: (typeof rows)[number]) => {
			const first = row.geometry?.[0];
			return (first?.xPx ?? 0) + (first?.borders?.left?.widthPx ?? 0) / 2;
		};
		expect(center(rows[0]!)).toBeCloseTo(center(rows[6]!));
		expect((rows[6]!.heightPx - rows[0]!.heightPx) * 0.75).toBeCloseTo(5.75);
		const content = streams((await exportFixture('borders')).bytes);
		// Native Word writes the paragraph rules in page points, with the wider rule ends.
		expect(content).toMatch(/69\.384 [\d.]+ 456\.55 0\.48 re\nf\*/);
		expect(content).toMatch(/69\.384 [\d.]+ 456\.55 2\.16 re\nf\*/);
	});

	it('draws each underline as a continuous font-sized rectangle', async () => {
		const result = await exportFixture('underline');
		const content = streams(result.bytes);
		const rects = [...content.matchAll(/^[\d.]+ [\d.]+ ([\d.]+) ([\d.]+) re$/gm)];
		expect(rects).toHaveLength(8);
		expect(rects.every((match) => Number(match[1]) > 120)).toBe(true);
		expect(new Set(rects.map((match) => match[2])).size).toBeGreaterThan(1);
	});

	it('reserves space for the run border and a script at the nominal font size', async () => {
		const { model } = await fixture('run-border-line-height');
		const { pages } = layoutDocumentModel(model, measurer);
		const [plain, bordered] = pages[0]?.columns[0]?.blocks ?? [];
		expect(bordered?.heightPx).toBeCloseTo((plain?.heightPx ?? 0) + 4);
		expect(bordered?.kind === 'paragraph' && bordered.lines[0]?.fragments[0]?.xPx).toBeCloseTo(2);
		const scripts = await pdfGlyphLines(
			(await exportFixture('superscript-larger-than-text')).bytes,
		);
		expect(scripts.filter(({ page, text }) => page === 0 && text.startsWith('Line'))).toHaveLength(
			52,
		);
	});

	it('counts end tags only when a control closing there changes inherited formatting', async () => {
		for (const [name, expected] of [
			['tags-end-props', 14.64],
			['tags-end-props-control', 10.32],
		] as const) {
			const lines = await pdfGlyphLines((await exportFixture(name)).bytes);
			const gaps = lines.flatMap((line, index) => {
				if (!line.text.startsWith('Nextparagraph')) return [];
				const preceding = lines
					.slice(0, index)
					.reverse()
					.find(({ text }) => text !== 'Outer' && text !== 'Else' && text !== 'Condition');
				return preceding ? [preceding.y - line.y] : [];
			});
			expect(gaps).toHaveLength(6);
			for (const gap of gaps) expect(Math.abs(gap - expected)).toBeLessThan(0.25);
		}
	});

	it('wraps at a space after an opening tag and retains numbering after deleted structure', async () => {
		const tags = await pdfGlyphLines((await exportFixture('tag-space-in-control')).bytes);
		expect(tags.filter(({ text }) => /^R[369]00/.test(text))).toHaveLength(3);
		expect(tags.filter(({ text }) => text.startsWith('incididunt'))).toHaveLength(3);
		const lines = await pdfGlyphLines(
			(await exportFixture('deleted-mark-before-deleted-table')).bytes,
		);
		expect(lines.map(({ text }) => text)).toEqual([
			'1.Itemone',
			'2.Itemtwo',
			'Headingtext',
			'3.Itemthree',
		]);
	});

	it('leaves out the saved result of a field without a code, as Word prints it', async () => {
		// Word 16 prints `Before after.` for a field whose code is missing or blank.
		const lines = await pdfGlyphLines((await exportFixture('blank-field-code')).bytes);
		expect(lines.map(({ text }) => text)).toEqual(['Beforeafter.', 'Blankcodeafter.']);
	});

	it.each(['note-lists', 'note-lists-reversed'])(
		'numbers the lists of the footnotes as one story in reference order, apart from the body (%s)',
		async (fixture) => {
			// Word 16: the body's item is `1.`; the footnotes' items count on from note to note (`1.`,
			// `2.`) in reference order, also when the notes part stores them the other way round, and
			// their dash bullets are drawn.
			const lines = await pdfGlyphLines((await exportFixture(fixture)).bytes);
			expect(lines.map(({ text }) => text).filter((text) => /(item|note)$/.test(text))).toEqual([
				'1.Bodyitem',
				'1.Numberedinthefirstnote',
				'–Dashinthefirstnote',
				'2.Numberedinthesecondnote',
				'–Dashinthesecondnote',
			]);
		},
	);
});
