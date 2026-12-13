import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { PptxHandler } from '../index';
import { exportPptxPdf } from './index';

it('keeps local artwork separate from the editable speaker notes in a native deck', async () => {
	// PowerPoint 16.0 Notes Page: insert a textbox on both pages; delete page two's notes placeholder.
	const file = await readFile(
		new URL('./fixtures/native-local-notes-artwork.pptx', import.meta.url),
	);
	const handler = new PptxHandler();
	const reloader = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(file).buffer);
		const [firstSlide, secondSlide] = data.slides;
		if (!firstSlide || !secondSlide) throw new Error('Expected two native notes pages');
		expect(firstSlide.notes).toBe('Original speaker notes');
		expect(secondSlide.notes).toBeUndefined();

		firstSlide.notes = 'Edited speaker notes';
		firstSlide.notesSegments = undefined;
		firstSlide.isDirty = true;
		const saved = await handler.save(data.slides);
		const reopened = await reloader.load(new Uint8Array(saved).buffer);
		expect(reopened.slides.map(({ notes }) => notes)).toEqual(['Edited speaker notes', undefined]);
		const pdf = await openPdf((await exportPptxPdf(reopened, { layout: 'notes' })).bytes);
		expect(pdf.pageCount).toBe(2);
		for (const [index, label] of ['Notes artwork 1', 'Notes artwork 2'].entries()) {
			const { spans } = await pdf.page(index);
			const artwork = spans.filter(({ text }) => text === label);
			expect(artwork).toHaveLength(1);
			// No-body artwork retains its authored location, not the notes-body fallback frame.
			expect(artwork[0]?.x).toBeCloseTo(77.2, 0);
			expect(spans.some(({ text }) => text === 'Edited speaker notes')).toBe(index === 0);
		}
	} finally {
		reloader.dispose();
		handler.dispose();
	}
});
