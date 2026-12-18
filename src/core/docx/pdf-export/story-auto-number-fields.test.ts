import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { openPdf } from '../../pdf/index';
import { exportDocxPdf } from './export-pdf';

// `story-fields.docx` (Word 16.0.20625): its PDF shows the header's AUTONUM as the bold error
// "Main Document Only." and counts LISTNUM through the header ("1)", "2)") and the footnotes.
it('draws the number fields of headers and footnotes as Word does in the PDF export', async () => {
	const { model } = await loadDocx(
		await readFile(new URL('../__fixtures__/computed-fields/story-fields.docx', import.meta.url)),
	);
	const { bytes } = await exportDocxPdf(model, { measurer: createFakeMeasurer() });
	const page = await (await openPdf(bytes)).page(0);
	const text = page.spans.map((span) => span.text).join('');
	expect(text).toContain('Main Document Only.');
	expect(text).toContain('1)');
	expect(text).toContain('2)');
	expect(text.split('Main Document Only.').length).toBe(2);
});
