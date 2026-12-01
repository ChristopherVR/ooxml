import { pdfDataPictureResource, pdfPictureResource, type PdfImageResource } from '../../pdf/write';
import { pictureLuminanceTransfer } from '../../drawingml/picture-effects';
import { safeZipPath } from '../../opc/zip-headers';
import type { PptxElement, PptxSlide } from '../core/types';

/** Reads raster bytes from an archive-relative part path. */
export type PptxPdfImageLoader = (path: string) => Promise<ArrayBuffer | undefined>;

/** Resolve lazily loaded pictures without editing the source presentation. */
export function presentationPictures(
	load: PptxPdfImageLoader | undefined,
	images: Map<string, PdfImageResource>,
	onUnsupportedBiLevel: () => void,
): (slide: PptxSlide) => Promise<PptxSlide> {
	const paths = new Map<string, string | undefined>();
	const biLevelPictures = new Map<string, Map<string, string>>();
	let resourceId = 0;
	function register(resource: PdfImageResource): string {
		// The SVG is an intermediate canvas. Supply the real bytes to its PDF painter.
		const href = `data:image/x-ooxml-pdf-resource,${++resourceId}`;
		images.set(href, resource);
		return href;
	}
	async function source(path: string | undefined, current: string | undefined) {
		if (current && /^data:image\/(?:png|jpe?g);base64,/i.test(current)) return current;
		if (!load || !path) return current;
		if (!paths.has(path)) {
			paths.set(path, undefined);
			try {
				const part = safeZipPath(path, false, (_code, message) => {
					throw new Error(message);
				});
				const bytes = await load(part);
				const resource = bytes && pdfPictureResource(new Uint8Array(bytes));
				if (resource) paths.set(path, register(resource));
			} catch {
				// An unreadable or unsafe picture becomes an omission like a missing part.
			}
		}
		return paths.get(path) ?? current;
	}
	async function biLevelSource(
		href: string,
		threshold: number,
		brightness: number,
		contrast: number,
	): Promise<string | undefined> {
		const variants = biLevelPictures.get(href) ?? new Map<string, string>();
		const key = `${threshold}:${brightness}:${contrast}`;
		const cached = variants.get(key);
		if (cached) return cached;
		const resource = images.get(href) ?? pdfDataPictureResource(href);
		const original =
			resource?.filter === 'DCTDecode'
				? await (await import('./jpeg-picture')).decodePdfJpeg(resource)
				: resource;
		if (
			!original ||
			original.filter ||
			original.data.length !== original.width * original.height * 3
		)
			return undefined;
		const converted = register(biLevelPicture(original, threshold, brightness, contrast));
		variants.set(key, converted);
		biLevelPictures.set(href, variants);
		return converted;
	}
	async function preparePicture(element: Extract<PptxElement, { type: 'image' | 'picture' }>) {
		const imageData = await source(element.imagePath, element.imageData);
		const effects = element.imageEffects;
		if (
			imageData &&
			effects &&
			typeof effects.biLevel === 'number' &&
			Number.isFinite(effects.biLevel)
		) {
			const {
				biLevel,
				biLevelRawXml: _source,
				alphaModFix,
				alphaModFixRawXml: _opacitySource,
				grayscale: _grayscale,
				grayscaleRawXml: _grayscaleSource,
				lum,
				...other
			} = effects;
			// Any other effect may change the samples before or after the threshold.
			// Grayscale is redundant: bi-level already reduces each sample to luminance.
			const threshold = Math.max(0, Math.min(100, biLevel));
			const brightness = (lum?.bright ?? 0) / 100;
			const contrast = (lum?.contrast ?? 0) / 100;
			const converted =
				Object.values(other).every((value) => value === undefined) &&
				Math.abs(brightness) <= 1 &&
				Math.abs(contrast) <= 1 &&
				(await biLevelSource(imageData, threshold, brightness, contrast));
			if (converted)
				return {
					...element,
					imageData: converted,
					imageEffects: alphaModFix === undefined ? undefined : { alphaModFix },
				};
			onUnsupportedBiLevel();
		}
		return { ...element, imageData };
	}
	async function prepare(elements: PptxElement[]) {
		const ready: PptxElement[] = [];
		for (const element of elements) {
			if (element.hidden) ready.push(element);
			else if (element.type === 'group')
				ready.push({ ...element, children: await prepare(element.children) });
			else if (element.type === 'image' || element.type === 'picture')
				ready.push(await preparePicture(element));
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

function biLevelPicture(
	image: PdfImageResource,
	threshold: number,
	brightness: number,
	contrast: number,
): PdfImageResource {
	const data = new Uint8Array(image.width * image.height);
	const cutoff = (threshold * 255) / 100;
	// PowerPoint changes the brightness of the thresholded pixels regardless
	// of the order of a:lum and a:biLevel in the image part.
	const { slope, intercept } = pictureLuminanceTransfer(brightness, contrast);
	const sample = (value: number) => Math.floor(Math.max(0, Math.min(1, value)) * 255);
	const low = sample(intercept);
	const high = sample(slope + intercept);
	for (let pixel = 0, offset = 0; pixel < data.length; pixel++, offset += 3) {
		// PowerPoint thresholds gamma-encoded luminance: at 25% pure red
		// is black, while at 65% pure green is still white.
		const luminance =
			(2126 * image.data[offset]! +
				7152 * image.data[offset + 1]! +
				722 * image.data[offset + 2]!) /
			10000;
		data[pixel] = luminance >= cutoff ? high : low;
	}
	return { ...image, colorSpace: 'DeviceGray', data };
}
