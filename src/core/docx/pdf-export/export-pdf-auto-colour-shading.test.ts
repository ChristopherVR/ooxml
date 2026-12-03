import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf/index';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { exportDocxPdf } from './export-pdf';

async function textColors(name: string): Promise<string[]> {
	const { model } = await loadDocx(
		await readFile(new URL(`../layout/fixtures/word-layout-reports/${name}.docx`, import.meta.url)),
	);
	const { bytes } = await exportDocxPdf(model, { measurer: createFakeMeasurer() });
	const page = await (await openPdf(bytes)).page(0);
	return page.spans.filter((span) => span.text.trim()).map((span) => span.color);
}

// Word 16 draws automatic-colour text white on a dark shading and keeps an explicit black (#436).
// The fixture has six white texts of two words (cells 000000, 371127, C00000 and paragraphs of the same
// three fills) and black ones on 404040, 595959 and 4472C4.
it('exports automatic text on dark shading in white (#436)', async () => {
	const colors = await textColors('issue-436-auto-colour-on-dark-shading');
	expect(colors.filter((color) => color.toLowerCase() === '#ffffff')).toHaveLength(12);
});

it('exports explicit black on dark shading in black (#436 control)', async () => {
	const colors = await textColors('issue-436-auto-colour-on-dark-shading-control');
	expect(colors.length).toBeGreaterThan(0);
	expect(colors).not.toContain('#ffffff');
});
