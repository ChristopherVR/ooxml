/** Save copied pictures with relationships owned by the receiving layout or master. */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../PptxHandler';
import { isImageLikeElement } from '../../types';

const png =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

const svg =
	'<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16"><rect width="16" height="16" fill="#14a465"/></svg>';

describe('copying a slide picture into a template', () => {
	it.each([
		['layout', false],
		['master', false],
		['layout', true],
		['master', true],
	] as const)(
		'keeps the picture in the %s after save and reopen (SVG: %s)',
		async (target, withSvg) => {
			const { handler, createSlide } = await PresentationBuilder.create();
			const builder = createSlide('Blank');
			builder.addImage(withSvg ? 'data:image/svg+xml,' + encodeURIComponent(svg) : png, {
				x: 20,
				y: 20,
				width: 100,
				height: 100,
				...(withSvg ? { svgFallback: png } : {}),
			});
			const source = new PptxHandler();
			const data = await source.load(Uint8Array.from(await handler.save([builder.build()])).buffer);
			const slide = data.slides[0];
			const master = data.slideMasters?.[0];
			const layout = master?.layouts?.find(({ path }) => path === slide?.layoutPath);
			const picture = slide?.elements.find(isImageLikeElement);
			if (!master || !layout || !picture) throw new Error('Missing original template or picture');
			expect(picture.imagePath).toMatch(/\.png$/u);
			if (withSvg) expect(picture.svgPath).toMatch(/\.svg$/u);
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
			if (withSvg) {
				expect(copied?.svgPath).toBe(picture.svgPath);
				expect(original?.svgPath).toBe(picture.svgPath);
				expect(await zip.file(copied?.svgPath ?? '')?.async('string')).toBe(svg);
			}
		},
	);
});
