import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { PdfDocument } from '../../pdf/document';
import { exportDocxPdf } from './index';
import { referenceFonts } from './__fixtures__/word-reference/reference';
import { pdfGlyphLines } from './__fixtures__/word-sizes/pdf-glyphs';

// The issue #650 attachment and its no-break control, exported from the original packages.
it.each(['column-break', 'no-column-break'])(
	'ends the %s columns on the same page',
	async (name) => {
		const source = await readFile(
			new URL(`./__fixtures__/continuous-column-break/${name}.docx`, import.meta.url),
		);
		const { model } = await loadDocx(new Uint8Array(source));
		const { bytes } = await exportDocxPdf(model, { fonts: referenceFonts() });
		const lines = await pdfGlyphLines(bytes);
		expect((await PdfDocument.open(bytes)).pages).toHaveLength(1);
		const before = lines.find((line) => line.text.startsWith('Textbeforethecolumns'));
		const after = lines.find((line) => line.text.startsWith('Textafterthecolumns'));
		expect(before).toBeDefined();
		expect(after).toBeDefined();
		expect(after?.x[0]).toBe(before?.x[0]);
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
