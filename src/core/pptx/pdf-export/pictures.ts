import { pdfDataPictureResource, pdfPictureResource, type PdfImageResource } from '../../pdf/write';
import { decodeBase64 } from '../../digest';
import { decodeGifFirstFrame } from '../../drawingml/gif-decode';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';
import { safeZipPath } from '../../opc/zip-headers';
import type { PptxElement, PptxImageEffects, PptxSlide } from '../core/types';
import {
	applyBakedEffects,
	hasBakeablePictureEffects,
	resolveBakedEffectSpec,
	type BakedEffectSpec,
} from '../core/utils/baked-picture-effects';
import { isSharedSlide } from '../core/utils/shared-model';
import type { PptxPdfMetafileContext } from './metafile-pictures';

export { backgroundTiles } from './background-tiles';
export { inlineMetafiles } from './metafile-pictures';
export { hasBakeablePictureEffects } from '../core/utils/baked-picture-effects';

/** Reads raster bytes from an archive-relative part path. */
export type PptxPdfImageLoader = (path: string) => Promise<ArrayBuffer | undefined>;

/** Decode PNG, JPEG, BMP, TIFF, or GIF bytes into a PDF image resource headlessly. */
async function decodePptxPictureBytes(bytes: Uint8Array): Promise<PdfImageResource | undefined> {
	const direct = pdfPictureResource(bytes);
	if (direct) return direct;
	if (bytes.length > RASTER_IMAGE_LIMITS.maxImageBytes) return undefined;
	if (bytes[0] === 0x42 && bytes[1] === 0x4d) {
		const { bmpEncodedImage, decodeBmp } = await import('../../drawingml/bmp-inspection');
		const embedded = bmpEncodedImage(bytes);
		if (embedded) {
			const resource = pdfPictureResource(embedded.bytes);
			if (resource?.width === embedded.width && resource.height === embedded.height)
				return resource;
		}
		const raster = decodeBmp(bytes, RASTER_IMAGE_LIMITS);
		if (raster) {
			const { width, height, rgb, alpha } = raster;
			return { width, height, data: rgb, ...(alpha ? { alpha: { data: alpha } } : {}) };
		}
	} else if (bytes[0] === bytes[1] && (bytes[0] === 0x49 || bytes[0] === 0x4d)) {
		try {
			const [{ hasTiffSignature, inspectTiff }, { decodeTiffPicture }] = await Promise.all([
				import('../../drawingml/tiff-picture'),
				import('../../drawingml/tiff-decode'),
			]);
			const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
			if (hasTiffSignature(view)) {
				const { width, height, rgb, alpha } = await decodeTiffPicture(
					inspectTiff(view, RASTER_IMAGE_LIMITS, { firstImageOnly: true }),
				);
				return { width, height, data: rgb, ...(alpha ? { alpha: { data: alpha } } : {}) };
			}
		} catch {
			// Unsupported or invalid TIFF.
		}
	} else if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
		try {
			if (inspectRasterImageStructure(bytes, RASTER_IMAGE_LIMITS).mimeType === 'image/gif') {
				const gif = decodeGifFirstFrame(bytes);
				if (gif) {
					const pixels = gif.width * gif.height;
					const rgb = new Uint8Array(pixels * 3);
					const alpha = new Uint8Array(pixels);
					let hasAlpha = false;
					for (let i = 0; i < pixels; i++) {
						rgb[i * 3] = gif.rgba[i * 4]!;
						rgb[i * 3 + 1] = gif.rgba[i * 4 + 1]!;
						rgb[i * 3 + 2] = gif.rgba[i * 4 + 2]!;
						const a = gif.rgba[i * 4 + 3]!;
						alpha[i] = a;
						if (a !== 255) hasAlpha = true;
					}
					return {
						width: gif.width,
						height: gif.height,
						data: rgb,
						...(hasAlpha ? { alpha: { data: alpha } } : {}),
					};
				}
			}
		} catch {
			// Invalid or oversized GIF.
		}
	}
	return undefined;
}

/** Fonts and the drawings of the EMF and WMF pictures that stay vectors, by their href. */
export type PptxPdfMetafiles = Pick<PptxPdfMetafileContext, 'fonts' | 'fontFiles'> & {
	drawings: Map<string, Element>;
};

/** Resolve lazily loaded pictures without editing the source presentation. */
export function presentationPictures(
	load: PptxPdfImageLoader | undefined,
	images: Map<string, PdfImageResource>,
	onUnsupportedEffect: () => void,
	metafiles?: PptxPdfMetafiles,
): (slide: PptxSlide) => Promise<PptxSlide> {
	const paths = new Map<string, string | undefined>();
	const backgrounds = new Map<string, string>();
	const effectPictures = new Map<string, Map<string, string>>();
	let resourceId = 0;
	function register(resource: PdfImageResource): string {
		// The SVG is an intermediate canvas. Supply the real bytes to its PDF painter.
		const href = `data:image/x-ooxml-pdf-resource,${++resourceId}`;
		images.set(href, resource);
		return href;
	}
	async function metafile(bytes: Uint8Array, size: { width: number; height: number }) {
		if (!metafiles) return undefined;
		const { prepareMetafilePicture } = await import('./metafile-pictures');
		const prepared = await prepareMetafilePicture(bytes, size, {
			images,
			...(metafiles.fonts && { fonts: metafiles.fonts }),
			...(metafiles.fontFiles && { fontFiles: metafiles.fontFiles }),
			decode: decodePptxPictureBytes,
			nextId: () => ++resourceId,
		});
		if (!prepared) return undefined;
		if ('image' in prepared) return register(prepared.image);
		// The slide SVG names the drawing; `inlineMetafiles` puts it in place of the picture.
		const href = `data:image/x-ooxml-pdf-metafile,${++resourceId}`;
		metafiles.drawings.set(href, prepared.svg);
		return href;
	}
	async function source(
		path: string | undefined,
		current: string | undefined,
		size: { width: number; height: number } = { width: 960, height: 540 },
	) {
		if (current && /^data:image\/(?:png|jpe?g);base64,/i.test(current)) return current;
		if (current) {
			const legacyData = /^data:image\/(?:bmp|x-ms-bmp|tiff?|gif);base64,/i.exec(current);
			if (legacyData && current.length <= 16 * 1024 * 1024) {
				try {
					const decoded = decodeBase64(current.slice(legacyData[0].length));
					const resource = decoded && (await decodePptxPictureBytes(decoded));
					if (resource) return register(resource);
				} catch {
					// Fall through to path loader.
				}
			}
		}
		if (!load || !path) return current;
		if (!paths.has(path)) {
			paths.set(path, undefined);
			try {
				const part = safeZipPath(path, false, (_code, message) => {
					throw new Error(message);
				});
				const bytes = await load(part);
				const array = bytes && new Uint8Array(bytes);
				const resource = array && (await decodePptxPictureBytes(array));
				if (resource) paths.set(path, register(resource));
				else if (array) paths.set(path, await metafile(array, size));
			} catch {
				// An unreadable or unsafe picture becomes an omission like a missing part.
			}
		}
		return paths.get(path) ?? current;
	}
	async function bakedSource(href: string, spec: BakedEffectSpec): Promise<string | undefined> {
		const variants = effectPictures.get(href) ?? new Map<string, string>();
		const key = JSON.stringify(spec);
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
		const converted = register(applyBakedEffects(original, spec));
		variants.set(key, converted);
		effectPictures.set(href, variants);
		return converted;
	}
	async function bakeColor(href: string | undefined, effects: PptxImageEffects | undefined) {
		if (!href || !effects || !hasBakeablePictureEffects(effects)) return undefined;
		const spec = resolveBakedEffectSpec(effects);
		const converted = spec && (await bakedSource(href, spec));
		if (!converted) onUnsupportedEffect();
		return converted;
	}
	async function preparePicture(element: Extract<PptxElement, { type: 'image' | 'picture' }>) {
		const imageData = await source(element.imagePath, element.imageData, element);
		const effects = element.imageEffects;
		const converted = effects && (await bakeColor(imageData, effects));
		return converted
			? {
					...element,
					imageData: converted,
					imageEffects:
						effects?.alphaModFix === undefined ? undefined : { alphaModFix: effects.alphaModFix },
				}
			: { ...element, imageData };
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
					posterFrameData: await source(element.posterFramePath, element.posterFrameData, element),
				});
			else if (element.type === 'ole')
				ready.push({
					...element,
					previewImageData: await source(
						element.previewImagePath,
						element.previewImageData ?? element.previewImage,
						element,
					),
				});
			else ready.push(element);
		}
		return ready;
	}
	async function background(url: string): Promise<string> {
		try {
			// The loader gives slide, layout and master images local object URLs.
			const response = await fetch(url);
			if (!response.ok) return url;
			const blob = await response.blob();
			if (blob.size > RASTER_IMAGE_LIMITS.maxImageBytes) return url;
			const resource = await decodePptxPictureBytes(new Uint8Array(await blob.arrayBuffer()));
			return resource ? register(resource) : url;
		} catch {
			// A revoked object URL is reported by the PDF painter as an omitted picture.
			return url;
		}
	}
	return async (slide) => {
		// A room names an unedited background by its package path. On a slide loaded locally,
		// a path without its image is a background that was removed.
		let backgroundImage = slide.backgroundImage;
		if (!backgroundImage && slide.backgroundImagePath && isSharedSlide(slide))
			backgroundImage = await source(slide.backgroundImagePath, undefined);
		if (backgroundImage?.startsWith('blob:')) {
			let href = backgrounds.get(backgroundImage);
			if (href === undefined) {
				href = await background(backgroundImage);
				backgrounds.set(backgroundImage, href);
			}
			backgroundImage = href;
		}
		// Loaded decks may already have baked colors. Apply only effects still on the slide.
		const effects = slide.backgroundImageProperties?.imageEffects;
		const recolored = effects && (await bakeColor(backgroundImage, effects));
		return {
			...slide,
			backgroundImage: recolored ?? backgroundImage,
			elements: await prepare(slide.elements),
		};
	};
}
