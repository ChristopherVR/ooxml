import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { loadDocx, twips } from '../index';
import { PdfDocument } from '../../pdf/document';
import { exportDocxPdf } from './index';
import { referenceFonts } from './__fixtures__/word-reference/reference';
import { pdfGlyphLines } from './__fixtures__/word-sizes/pdf-glyphs';

// The issue #650 attachment and its no-break control, exported from the original packages.
it.each([
	['column-break', 160, 235.7],
	['no-column-break', 100, 226.7],
	['no-column-break', 160, 228.5],
	['no-column-break', 240, 240.5],
] as const)(
	'places the final paragraph after %s with %i twips of paragraph spacing',
	async (name, spacingAfter, afterBaselinePt) => {
		const source = await readFile(
			new URL(`./__fixtures__/continuous-column-break/${name}.docx`, import.meta.url),
		);
		const { model } = await loadDocx(new Uint8Array(source));
		if (!model.paragraphStyles) throw new Error('Expected the fixture styles');
		model.paragraphStyles.docDefaults.spacingAfterTwips = twips(spacingAfter);
		const { bytes } = await exportDocxPdf(model, { fonts: referenceFonts() });
		const lines = await pdfGlyphLines(bytes);
		expect((await PdfDocument.open(bytes)).pages).toHaveLength(1);
		const before = lines.find((line) => line.text.startsWith('Textbeforethecolumns'));
		const after = lines.find((line) => line.text.startsWith('Textafterthecolumns'));
		expect(before).toBeDefined();
		expect(after).toBeDefined();
		expect(after?.x[0]).toBe(before?.x[0]);
		// Word 16 PDF baselines, converted from the top of the 841.9 pt page.
		expect(after?.y).toBeCloseTo(841.9 - afterBaselinePt, 1);
		const columns = lines.filter(
			(line) => before && after && line.y < before.y && line.y > after.y,
		);
		const left = columns.find((line) => line.text.startsWith('Leftcolumn,first'));
		const right = columns.find((line) => line.text.includes('Rightcolumn,first'));
		expect(left).toBeDefined();
		expect(right).toBeDefined();
		if (name === 'column-break' && right) {
			expect(right.x[right.text.indexOf('Rightcolumn,first')]).toBeGreaterThan(
				left?.x[0] ?? Infinity,
			);
			expect(right?.y).toBe(left?.y);
		}
	},
);

// The issue #694 attachment: a wrapNone picture anchored in the first column paragraph, far below
// the text, and its no-picture control. Word 16 balances both on one page (baselines from the top).
it.each(['float-colbreak', 'nofloat-colbreak'])(
	'balances the columns around a picture that text does not wrap in %s (#694)',
	async (name) => {
		const source = await readFile(
			new URL(`./__fixtures__/continuous-column-break/${name}.docx`, import.meta.url),
		);
		const { model, media } = await loadDocx(new Uint8Array(source));
		const { bytes } = await exportDocxPdf(model, {
			...(media ? { media } : {}),
			fonts: referenceFonts(),
		});
		expect((await PdfDocument.open(bytes)).pages).toHaveLength(1);
		const lines = await pdfGlyphLines(bytes);
		const last = lines.find((line) => line.text.includes('Rightcolumnlastline'));
		const after = lines.find((line) => line.text.startsWith('Textafterthecolumns'));
		expect(last?.y).toBeCloseTo(841.9 - 229.0, 0);
		expect(after?.y).toBeCloseTo(841.9 - 266.4, 0);
	},
);
