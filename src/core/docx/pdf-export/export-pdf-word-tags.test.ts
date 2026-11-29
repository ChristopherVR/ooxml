// @vitest-environment node
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { exportDocxPdf } from './index';
import { referenceFonts } from './__fixtures__/word-reference/reference';
import { pdfGlyphLines, type PdfGlyphLine } from './__fixtures__/word-sizes/pdf-glyphs';
import reference from './__fixtures__/word-tags/word-tags.json';

/** Word 16.0.20625's Save as PDF of each document, as `extract-word.ts` read it. */
const WORD: Record<keyof typeof reference, PdfGlyphLine[]> = reference;

async function exported(name: string): Promise<PdfGlyphLine[]> {
	const docx = readFileSync(new URL(`./__fixtures__/word-tags/${name}.docx`, import.meta.url));
	const { model } = await loadDocx(new Uint8Array(docx));
	const { bytes } = await exportDocxPdf(model, {
		fonts: referenceFonts(),
		now: new Date('2026-11-28T00:00:00Z'),
	});
	return pdfGlyphLines(bytes);
}

describe('tags after an untagged content control (#415)', async () => {
	const ours = await exported('issue-415-tags-after-untagged-control');
	const word = WORD['issue-415'];

	it("breaks all 104 paragraphs' lines where Word does", () => {
		expect(ours.map(({ page, text }) => ({ page, text }))).toEqual(
			word.map(({ page, text }) => ({ page, text })),
		);
	});

	it("puts each text glyph within 1.5 pt of Word's and ends the line like Word", () => {
		const rms = (values: number[]) =>
			Math.sqrt(values.reduce((sum, value) => sum + value * value, 0) / values.length);
		const errors = word.flatMap((line, index) =>
			line.x.map((x, glyph) => Math.abs(ours[index]!.x[glyph]! - x)),
		);
		expect(rms(errors)).toBeLessThanOrEqual(0.32);
		expect(Math.max(...errors)).toBeLessThanOrEqual(1.45);
		// Word compresses an overfull line to end at the margin: each space first gives up exactly 1/4
		// of its width, then whole 1/600 inch rows from every glyph with the remainder from the end,
		// and Word's per-glyph advance/TJ rule produces the one-row ripples.
		const ends = word
			.filter((line) => line.font.includes('Arial') && line.x.at(-1)! > 505)
			.map((line) => Math.abs(ours[word.indexOf(line)]!.x.at(-1)! - line.x.at(-1)!));
		expect(ends.length).toBeGreaterThan(40);
		expect(rms(ends)).toBeLessThanOrEqual(0.32);
		expect(Math.max(...ends)).toBeLessThanOrEqual(0.95);
	});
});

describe.each([
	['bug', 'issue-427-tags-wrap-in-untagged-control', 'issue-427-bug'],
	['control', 'issue-427-tags-wrap-in-tagged-control', 'issue-427-control'],
] as const)('last line of a tagged control, %s (#427)', async (_label, docx, key) => {
	const ours = await exported(docx);
	const word = WORD[key];

	it('puts the lines and the next paragraph on the same baselines as Word', () => {
		expect(ours.map((line) => line.text)).toEqual(word.map((line) => line.text));
		const errors = word.map((line, index) => Math.abs(ours[index]!.y - line.y));
		expect(Math.max(...errors)).toBeLessThanOrEqual(0.25);
	});
});

describe.each([
	['end tag mid-paragraph', 'issue-434-end-tag-mid-paragraph', 'issue-434-bug'],
	['inner control tagged', 'issue-434-end-tag-mid-paragraph-inner-tagged', 'issue-434-control'],
	['two lines with an end tag', 'issue-434-two-tag-lines', 'issue-434-two'],
] as const)('lines after the end tag of a tagged control, %s (#434)', async (_label, docx, key) => {
	const ours = await exported(docx);
	const word = WORD[key];

	it('keeps the lines of the paragraph apart and takes the reduction off its last line', () => {
		expect(ours.map((line) => line.text)).toEqual(word.map((line) => line.text));
		const errors = word.map((line, index) => Math.abs(ours[index]!.y - line.y));
		expect(Math.max(...errors)).toBeLessThanOrEqual(0.25);
	});
});
