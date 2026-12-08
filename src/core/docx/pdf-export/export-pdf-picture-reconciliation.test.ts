import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { loadDocx } from '../index';
import { createLayoutSession } from '../layout/layout-session';
import { pageLines } from '../pdf-import/lines';
import { createEstimatedMeasurer, exportDocxPdf } from './index';

const fixture = new URL(
	'./__fixtures__/picture-reconciliation/ordinary-table.docx',
	import.meta.url,
);
const nativeImageCounts = [
	1, 1, 1, 0, 1, 0, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 0, 0, 1, 1, 0, 1, 1, 0, 1, 1, 1, 0, 0, 0,
];

// Word 16.0.20625, Save as PDF: two next-page sections with one ordinary in-flow table.
it('keeps Word’s picture and table pagination in PDF export and incremental layout', async () => {
	const { model, media } = await loadDocx(readFileSync(fixture));
	if (!media) throw new Error('Missing fixture images');
	const { bytes } = await exportDocxPdf(model, { media, taggedPdf: false });
	const pdf = await openPdf(bytes);
	expect(pdf.pageCount).toBe(32);
	const pages = await Promise.all(nativeImageCounts.map((_, index) => pdf.page(index)));
	expect(pages.map((page) => page.images.length)).toEqual(nativeImageCounts);
	expect(pages.every((page) => page.images.length || page.spans.length)).toBe(true);
	const lines = pages.map((page) => pageLines(page.index, page.spans).lines);
	expect(lines.flat()).toHaveLength(92);
	for (const [page, text] of [
		[12, 'f9-line-1'],
		[22, 'f6-line-1'],
	] as const) {
		expect(lines[page - 1]?.find((line) => line.text.trim() === text)?.baseline).toBeCloseTo(
			27.02,
			2,
		);
	}

	const session = createLayoutSession(createEstimatedMeasurer(), { incremental: true });
	const initial = session.layoutDocumentModel(model);
	const images = (result: typeof initial) => result.pages.map((page) => page.floats?.length ?? 0);
	expect(images(initial)).toEqual(nativeImageCounts);
	let changed = false;
	const blocks = model.blocks.map((block) => {
		if (
			block.type !== 'paragraph' ||
			!block.runs.some(
				(run) => 'text' in run && typeof run.text === 'string' && run.text.includes('p13-line-3'),
			)
		)
			return block;
		changed = true;
		return {
			...block,
			runs: block.runs.map((run) =>
				'text' in run && typeof run.text === 'string' && run.text.includes('p13-line-3')
					? { ...run, text: run.text.replace('p13-line-3', 'p13-line-4') }
					: run,
			),
		};
	});
	expect(changed).toBe(true);
	const edited = session.layoutDocumentModel({ ...model, blocks });
	expect(images(edited)).toEqual(nativeImageCounts);
	expect(edited.pages[0]).toBe(initial.pages[0]);
});
