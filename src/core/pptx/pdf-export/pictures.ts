import { pdfDataPictureResource, pdfPictureResource, type PdfImageResource } from '../../pdf/write';
import { decodeBase64 } from '../../digest';
import { decodeLegacyRaster } from '../../drawingml/legacy-raster';
import {
	keepPictureDensity,
	pictureUrlDensity,
	readPictureDensity,
	type PixelDensity,
} from '../../drawingml/picture-density';
import { RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';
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
import { pptxPdfPictureKind } from './picture-mime';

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
		const { bmpEncodedImage } = await import('../../drawingml/bmp-inspection');
		const embedded = bmpEncodedImage(bytes);
		if (embedded) {
			const resource = pdfPictureResource(embedded.bytes);
			if (resource?.width === embedded.width && resource.height === embedded.height)
				return resource;
		}
	}
	const raster = await decodeLegacyRaster(bytes);
	if (!raster) return undefined;
	const { width, height, rgb, alpha } = raster;
	return { width, height, data: rgb, ...(alpha ? { alpha: { data: alpha } } : {}) };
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
	function register(resource: PdfImageResource, density: PixelDensity): string {
		// The SVG is an intermediate canvas. Supply the real bytes to its PDF painter.
		const href = `data:image/x-ooxml-pdf-resource,${++resourceId}`;
		images.set(href, resource);
		keepPictureDensity(href, density);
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
		if ('image' in prepared) return register(prepared.image, readPictureDensity(bytes));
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
		const kind = pptxPdfPictureKind(current);
		if (kind === 'direct') return current;
		if (kind === 'legacy' && current && current.length <= 16 * 1024 * 1024) {
			try {
				const decoded = decodeBase64(current.slice(current.indexOf(',') + 1));
				const resource = decoded && (await decodePptxPictureBytes(decoded));
				if (resource) return register(resource, readPictureDensity(decoded));
			} catch {
				// Fall through to path loader.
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
				if (resource) paths.set(path, register(resource, readPictureDensity(array)));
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
		const converted = register(applyBakedEffects(original, spec), pictureUrlDensity(href));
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
			const bytes = new Uint8Array(await blob.arrayBuffer());
			const resource = await decodePptxPictureBytes(bytes);
			return resource ? register(resource, readPictureDensity(bytes)) : url;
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
