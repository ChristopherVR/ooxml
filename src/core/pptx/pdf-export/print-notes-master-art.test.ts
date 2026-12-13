import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { PptxHandler } from '../index';
import { exportPptxPdf } from './index';

it('prints Notes Master artwork unless a native notes page hides master shapes', async () => {
	// Authored and exported in PowerPoint 16.0. The second page opts out of master shapes.
	const fixture = new URL('./fixtures/native-notes-master-art.pptx', import.meta.url);
	const file = await readFile(fixture);
	const loader = new PptxHandler();
	try {
		const data = await loader.load(new Uint8Array(file).buffer);
		const pdf = await openPdf((await exportPptxPdf(data, { layout: 'notes' })).bytes);
		expect(pdf.pageCount).toBe(2);
		const first = (await pdf.page(0)).spans.map(({ text }) => text);
		const second = (await pdf.page(1)).spans.map(({ text }) => text);
		expect(first.filter((t) => t === 'Notes master artwork')).toHaveLength(1);
		expect(first).toContain('Showing notes');
		expect(second).not.toContain('Notes master artwork');
		expect(second).toContain('Opt-out notes');
		expect(data.slides.map(({ notesShowMasterShapes }) => notesShowMasterShapes)).toEqual([
			undefined,
			false,
		]);
	} finally {
		loader.dispose();
	}
});
