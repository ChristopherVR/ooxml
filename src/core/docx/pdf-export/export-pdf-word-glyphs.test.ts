// @vitest-environment node
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx } from '../index';
import { exportDocxPdf } from './index';
import { referenceFonts } from './__fixtures__/word-reference/reference';
import { pdfGlyphLines, type PdfGlyphLine } from './__fixtures__/word-sizes/pdf-glyphs';
import reference from './__fixtures__/word-sizes/word-glyphs.json';

/** Word's lines, as `__fixtures__/word-sizes/extract-word.ts` read them from its PDFs. */
type WordLine = Omit<PdfGlyphLine, 'x'> & { x?: number[] };
type Name =
	| 'font-sizes'
	| 'glyph-positions'
	| 'line-pitch'
	| 'line-pitch-letter'
	| 'font-sizes-print-to-pdf'
	| 'glyph-positions-print-to-pdf';
const WORD: Record<Name, WordLine[]> = reference;

async function exported(name: keyof typeof WORD): Promise<PdfGlyphLine[]> {
	const file = name.replace('-print-to-pdf', '');
	const docx = readFileSync(new URL(`./__fixtures__/word-sizes/${file}.docx`, import.meta.url));
	const { model } = await loadDocx(new Uint8Array(docx));
	const { bytes } = await exportDocxPdf(model, {
		fonts: referenceFonts(),
		now: new Date('2026-11-28T00:00:00Z'),
	});
	return pdfGlyphLines(bytes);
}

const rms = (values: number[]) =>
	Math.sqrt(values.reduce((sum, value) => sum + value * value, 0) / values.length);
const worst = (values: number[]) => Math.max(...values.map(Math.abs));

it.each([
	['colour', {}, { color: '#A00000' }],
	['editing session', { revisionSessionId: '00110000' }, { revisionSessionId: '00220000' }],
	['formatting session', { formattingSessionId: '00110000' }, { formattingSessionId: '00220000' }],
] as const)(
	'places %s changes at Word device advances within a word',
	async (_boundary, first, second) => {
		const model = createDocument();
		model.page = {
			width: 816,
			height: 1056,
			marginTop: 96,
			marginBottom: 96,
			marginLeft: 96,
			marginRight: 96,
		};
		model.blocks = [
			{
				type: 'paragraph',
				id: 'p',
				runs: ['Befor', 'e the sh', 'op clo', 'ses, we need to order paper and ink.'].map(
					(text, i) => ({
						text,
						fontFamily: 'Liberation Sans',
						fontSize: 12,
						...(i % 2 ? second : first),
					}),
				),
			},
		];
		const { bytes } = await exportDocxPdf(model, { fonts: referenceFonts() });
		const [line] = await pdfGlyphLines(bytes);
		// Word starts the next run at each of these positions for each of the tested boundaries.
		expect([line?.x[5], line?.x[11], line?.x[16]].map((x) => Number(x?.toFixed(3)))).toEqual([
			100.82, 143.42, 175.58,
		]);
	},
);

/**
 * The tolerances each document reaches today: baseline rms and worst, pitch share, glyph x. The
 * PDFs attached to #382 came from a printer whose 0.024 pt y steps fall about a tenth closer
 * together than Microsoft Print to PDF's, which the export follows (`wordPdfPageBaselinePx`), so
 * some of their lines are a step off; `*-print-to-pdf` are Word's PDFs of the same files made with
 * Microsoft Print to PDF, where only the lines a row off Word's are left.
 */
const LIMITS: Record<Name, { y: [number, number]; pitch: number; x?: [number, number] }> = {
	// Every line (387 of 387) matches Word's row and pitch; attached PDFs differ only by their printer's 0.024 pt step.
	'font-sizes': { y: [0.015, 0.032], pitch: 1, x: [0.038, 0.25] },
	// Justified lines and paragraphs with space after: every line (66 of 66) matches Word's pitch (100%).
	'glyph-positions': { y: [0.015, 0.032], pitch: 1, x: [0.076, 0.39] },
	// Every line (387 of 387) on Word's exact row and 1/3000 inch step (only 0.004 pt PDF rounding left).
	'font-sizes-print-to-pdf': { y: [0.004, 0.005], pitch: 1 },
	// Every line (66 of 66) on Word's row and step, including final lines with space after.
	'glyph-positions-print-to-pdf': { y: [0.004, 0.005], pitch: 1 },
	// Every line on Word's row and step, and every glyph within a row of Word's x.
	'line-pitch': { y: [0.003, 0.005], pitch: 1, x: [0.02, 0.115] },
	'line-pitch-letter': { y: [0.003, 0.005], pitch: 1, x: [0.012, 0.11] },
};

/** How many 1/600 inch rows the baseline steps down from the line before, on the same page. */
const pitches = (lines: { page: number; y: number }[]) =>
	lines.slice(1).flatMap((line, index) => {
		const before = lines[index]!;
		return line.page === before.page ? [Math.round(((before.y - line.y) * 600) / 72)] : [];
	});

/**
 * The export against Word 16's Save as PDF, glyph by glyph: the sizes written in `Tf`, every
 * baseline, the line-to-line pitch in whole 1/600 inch rows and the glyph positions. The first two
 * documents are the ones attached to issue #382; `line-pitch*.docx` were made for the baseline
 * rule (`wordBaselinePx`) and saved as PDF by Word 16. The tolerances are what the export reaches
 * today; Word's glyph advance rule is still open in `docs/project/parity-checklist.md`. The test fonts
 * (Carlito, Liberation) have the advances and vertical metrics of the fonts Word used (Calibri,
 * Times New Roman, Arial).
 */
describe.each([
	'font-sizes',
	'glyph-positions',
	'line-pitch',
	'line-pitch-letter',
	'font-sizes-print-to-pdf',
	'glyph-positions-print-to-pdf',
] as const)("%s against Word's PDF", async (name) => {
	const ours = await exported(name);
	const word = WORD[name];

	it('draws the same lines, in the same order, on the same pages', () => {
		expect(ours.map(({ page, text }) => ({ page, text }))).toEqual(
			word.map(({ page, text }) => ({ page, text })),
		);
	});

	it("writes every line at Word's drawn size", () => {
		expect(ours.map((line) => Math.round(line.size * 1000) / 1000)).toEqual(
			word.map((line) => line.size),
		);
	});

	it("puts every baseline within a row of Word's", () => {
		const errors = word.map((line, index) => ours[index]!.y - line.y);
		expect(rms(errors)).toBeLessThanOrEqual(LIMITS[name].y[0]);
		expect(worst(errors)).toBeLessThanOrEqual(LIMITS[name].y[1]);
	});

	it("steps from line to line by Word's pitch", () => {
		const expected = pitches(word);
		const actual = pitches(ours);
		const same = expected.filter((pitch, index) => pitch === actual[index]).length;
		expect(expected.length).toBeGreaterThan(30);
		expect(same / expected.length).toBeGreaterThanOrEqual(LIMITS[name].pitch);
	});

	it.skipIf(!LIMITS[name].x)("keeps the glyphs near Word's positions", () => {
		const errors = word.flatMap((line, index) =>
			(line.x ?? []).map((x, glyph) => ours[index]!.x[glyph]! - x),
		);
		expect(errors.length).toBeGreaterThan(500);
		// Short left-aligned lines stay within a third of a point of Word; the long justified lines
		// of glyph-positions.docx drift further, by Word's unknown advances and word spacing.
		const [rmsLimit, maxLimit] = LIMITS[name].x!;
		expect(rms(errors)).toBeLessThanOrEqual(rmsLimit);
		expect(worst(errors)).toBeLessThanOrEqual(maxLimit);
	});
});
