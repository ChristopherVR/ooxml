/** Save a copied raster image with a relationship owned by the receiving layout or master. */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../PptxHandler';
import { isImageLikeElement } from '../../types';

const png =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

describe('copying a slide picture into a template', () => {
	it.each(['layout', 'master'] as const)(
		'keeps the raster picture in the %s after save and reopen',
		async (target) => {
			const { handler, createSlide } = await PresentationBuilder.create();
			const builder = createSlide('Blank');
			builder.addImage(png, { x: 20, y: 20, width: 100, height: 100 });
			const source = new PptxHandler();
			const data = await source.load(Uint8Array.from(await handler.save([builder.build()])).buffer);
			const slide = data.slides[0];
			const master = data.slideMasters?.[0];
			const layout = master?.layouts?.find(({ path }) => path === slide?.layoutPath);
			const picture = slide?.elements.find(isImageLikeElement);
			if (!master || !layout || !picture) throw new Error('Missing original template or picture');
			expect(picture.imagePath).toMatch(/\.png$/u);
			const destination = target === 'master' ? master : layout;
			destination.elements = [
				...(destination.elements ?? []),
				{ ...picture, id: 'copied-picture', imageData: undefined },
			];
			const saved = await source.save(data.slides, { slideMasters: [master] });
			const output = await new PptxHandler().load(Uint8Array.from(saved).buffer);
			const outMaster = output.slideMasters?.[0];
			const out =
				target === 'master'
					? outMaster
					: outMaster?.layouts?.find(({ path }) => path === layout.path);
			const copied = out?.elements?.find(isImageLikeElement);
			expect(copied?.imagePath).toBe(picture.imagePath);
			const zip = await JSZip.loadAsync(saved);
			expect(await zip.file(copied?.imagePath ?? '')?.async('base64')).toBe(png.split(',')[1]);
			const original = output.slides[0]?.elements.find(isImageLikeElement);
			expect(original?.imagePath).toBe(picture.imagePath);
		},
	);
});
