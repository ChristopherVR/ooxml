import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { decodePng } from '../../drawingml/raster-decode';
import { openPdf } from '../../pdf';
import { PptxHandler } from '../index';
import { exportPptxPdf } from './index';

it.each([false, true])(
	'keeps the native notes-page picture at its authored position (eager: %s)',
	async (eagerDecodeImages) => {
		const original = await readFile(
			new URL('./fixtures/native-notes-picture.pptx', import.meta.url),
		);
		const loader = new PptxHandler();
		const reloader = new PptxHandler();
		try {
			const data = await loader.load(new Uint8Array(original).buffer, { eagerDecodeImages });
			const slide = data.slides[0];
			if (!slide) throw new Error('Expected one native notes page');
			expect(slide.notes).toBe('Speaker notes with picture');
			expect(slide.notesShapes?.find((shape) => shape.type === 'picture')?.altText).toBe(
				'Orange notes illustration',
			);

			slide.notes = 'Edited speaker notes';
			slide.notesSegments = undefined;
			slide.isDirty = true;
			const saved = await loader.save(data.slides);
			const reopened = await reloader.load(new Uint8Array(saved).buffer, { eagerDecodeImages });
			const { bytes, report } = await exportPptxPdf(reopened, {
				layout: 'notes',
				...(!eagerDecodeImages && { loadImage: (part) => reloader.getMediaArrayBuffer(part) }),
			});
			expect(report.omitted).toEqual([]);
			const pdf = await openPdf(bytes);
			const page = await pdf.page(0, { images: true });
			expect(page.spans.some(({ text }) => text === 'Edited speaker notes')).toBe(true);
			expect(page.images).toHaveLength(1);
			const image = page.images[0];
			if (!image?.data) throw new Error('Expected embedded notes-picture pixels');
			expect(decodePng(image.data)?.rgb.slice(0, 3)).toEqual(Uint8Array.of(200, 60, 30));
			expect(image.x).toBeCloseTo(72, 0);
			expect(image.y).toBeCloseTo(473, 0);
			expect(image.width).toBeCloseTo(144, 0);
			expect(image.height).toBeCloseTo(108, 0);
		} finally {
			reloader.dispose();
			loader.dispose();
		}
	},
);
