import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { PdfDocument } from '../../pdf/document';
import { PdfStream } from '../../pdf/objects';
import { PptxHandler } from '../index';
import { exportPptxPdf } from './index';

it('paints native solid table bands and retains direct cell colours', async () => {
	const deck = new Uint8Array(
		await readFile(
			new URL('../__tests__/fixtures/corpus/smartart-chart-table-mix.pptx', import.meta.url),
		),
	);
	const presentation = await new PptxHandler().load(deck.buffer);
	const table = presentation.slides[5]?.elements.find((element) => element.type === 'table');
	const override = table?.tableData?.rows[0]?.cells[2];
	if (!table || !override) throw new Error('Expected the native sample table and header');
	override.style = { ...override.style, backgroundColor: '#ff00ff', color: '#00ff00' };
	const { bytes } = await exportPptxPdf(presentation, { slides: [5] });
	const page = await (await openPdf(bytes)).page(0);
	const colors = new Map(page.spans.map(({ text, color }) => [text, color.toLowerCase()]));
	expect(colors.get('Metric')).toBe('#ffffff');
	expect(colors.get('Actual')).toBe('#00ff00');
	expect(colors.get('NPS')).toBe('#000000');

	const document = await PdfDocument.open(bytes);
	const stream = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(stream instanceof PdfStream)) throw new Error('Expected the exported page content stream');
	const content = new TextDecoder().decode(await document.streamBytes(stream));
	// The native header and its first and second data rows use #156082, #CCD2D8 and #E7EAED.
	expect(content).toContain('0.082353 0.376471 0.509804 rg');
	expect(content).toContain('0.8 0.823529 0.847059 rg');
	expect(content).toContain('0.905882 0.917647 0.929412 rg');
	expect(content).toContain('1 0 1 rg');
});
