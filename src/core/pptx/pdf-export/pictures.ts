import { pdfPictureResource, type PdfImageResource } from '../../pdf/write';
import type { PptxElement, PptxSlide } from '../core/types';

/** Reads raster bytes from an archive-relative part path. */
export type PptxPdfImageLoader = (path: string) => Promise<ArrayBuffer | undefined>;

/** Resolve lazily loaded pictures without editing the source presentation. */
export function presentationPictures(
	load: PptxPdfImageLoader,
	images: Map<string, PdfImageResource>,
): (slide: PptxSlide) => Promise<PptxSlide> {
	const paths = new Map<string, string | undefined>();
	async function source(path: string | undefined, current: string | undefined) {
		if (current && /^data:image\/(?:png|jpe?g);base64,/i.test(current)) return current;
		if (!path || /^(?:[a-z][a-z\d+.-]*:|\/|\\)/i.test(path)) return current;
		if (!paths.has(path)) {
			const bytes = await load(path);
			const resource = bytes && pdfPictureResource(new Uint8Array(bytes));
			if (resource) {
				// The SVG is an intermediate canvas. Supply the real bytes to its PDF painter.
				const href = `data:image/x-ooxml-pdf-resource,${paths.size}`;
				images.set(href, resource);
				paths.set(path, href);
			} else paths.set(path, undefined);
		}
		return paths.get(path) ?? current;
	}
	async function prepare(elements: PptxElement[]) {
		const ready: PptxElement[] = [];
		for (const element of elements) {
			if (element.hidden) ready.push(element);
			else if (element.type === 'group')
				ready.push({ ...element, children: await prepare(element.children) });
			else if (element.type === 'image' || element.type === 'picture')
				ready.push({ ...element, imageData: await source(element.imagePath, element.imageData) });
			else if (element.type === 'media')
				ready.push({
					...element,
					posterFrameData: await source(element.posterFramePath, element.posterFrameData),
				});
			else if (element.type === 'ole')
				ready.push({
					...element,
					previewImageData: await source(
						element.previewImagePath,
						element.previewImageData ?? element.previewImage,
					),
				});
			else ready.push(element);
		}
		return ready;
	}
	return async (slide) => ({ ...slide, elements: await prepare(slide.elements) });
}
