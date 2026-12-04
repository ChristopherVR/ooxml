import {
	parseColor,
	pdfDataPictureResource,
	pdfPictureResource,
	type PdfImageResource,
} from '../../pdf/write';
import { hslToRgb, rgbToHsl } from '../../color/color-primitives';
import { decodeBase64 } from '../../digest';
import { decodeGifFirstFrame } from '../../drawingml/gif-decode';
import { pictureLuminanceTransfer } from '../../drawingml/picture-effects';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';
import { safeZipPath } from '../../opc/zip-headers';
import type { PptxElement, PptxImageEffects, PptxSlide } from '../core/types';
import type { PptxPdfMetafileContext } from './metafile-pictures';

export { backgroundTiles } from './background-tiles';
export { inlineMetafiles } from './metafile-pictures';

/** Reads raster bytes from an archive-relative part path. */
export type PptxPdfImageLoader = (path: string) => Promise<ArrayBuffer | undefined>;

/** Whether `effects` includes a pixel-level color transform that PDF export can bake. */
export function hasBakeablePictureEffects(effects: PptxImageEffects | undefined): boolean {
	if (!effects) return false;
	return (
		(typeof effects.biLevel === 'number' && Number.isFinite(effects.biLevel)) ||
		effects.grayscale === true ||
		effects.lum !== undefined ||
		(typeof effects.brightness === 'number' &&
			Number.isFinite(effects.brightness) &&
			effects.brightness !== 0) ||
		(typeof effects.contrast === 'number' &&
			Number.isFinite(effects.contrast) &&
			effects.contrast !== 0) ||
		(typeof effects.saturation === 'number' &&
			Number.isFinite(effects.saturation) &&
			effects.saturation !== 0) ||
		effects.duotone !== undefined ||
		effects.clrChange !== undefined ||
		effects.colorWash !== undefined
	);
}

interface BakedEffectSpec {
	biLevel?: number;
	grayscale?: boolean;
	brightness: number;
	contrast: number;
	saturation?: number;
	duotone?: readonly [readonly [number, number, number], readonly [number, number, number]];
	clrChange?: {
		from: readonly [number, number, number];
		to?: readonly [number, number, number];
		transparent: boolean;
	};
	colorWash?: {
		color: readonly [number, number, number];
		opacity: number;
	};
}

function parseRgb255(hex: string | undefined): readonly [number, number, number] | undefined {
	const parsed = parseColor(hex);
	if (!parsed) return undefined;
	return [Math.round(parsed.r * 255), Math.round(parsed.g * 255), Math.round(parsed.b * 255)];
}

function resolveBakedEffectSpec(effects: PptxImageEffects): BakedEffectSpec | undefined {
	const {
		biLevel,
		biLevelRawXml: _biLevelXml,
		alphaModFix: _alphaModFix,
		alphaModFixRawXml: _alphaModFixXml,
		grayscale,
		grayscaleRawXml: _grayscaleXml,
		lum,
		brightness: legacyBright,
		contrast: legacyContrast,
		saturation,
		duotone,
		clrChange,
		colorWash,
		...other
	} = effects;
	if (!Object.values(other).every((value) => value === undefined)) return undefined;
	const brightness = ((lum?.bright ?? 0) + (legacyBright ?? 0)) / 100;
	const contrast = ((lum?.contrast ?? 0) + (legacyContrast ?? 0)) / 100;
	if (!Number.isFinite(brightness) || !Number.isFinite(contrast)) return undefined;
	if (Math.abs(brightness) > 1 || Math.abs(contrast) > 1) return undefined;
	if (saturation !== undefined && (!Number.isFinite(saturation) || Math.abs(saturation) > 100))
		return undefined;
	let parsedDuotone: BakedEffectSpec['duotone'];
	if (duotone) {
		const c1 = parseRgb255(duotone.color1);
		const c2 = parseRgb255(duotone.color2);
		if (!c1 || !c2) return undefined;
		parsedDuotone = [c1, c2];
	}
	let parsedClrChange: BakedEffectSpec['clrChange'];
	if (clrChange) {
		const from = parseRgb255(clrChange.clrFrom);
		if (!from) return undefined;
		const to = clrChange.clrToTransparent ? undefined : parseRgb255(clrChange.clrTo);
		if (!clrChange.clrToTransparent && !to) return undefined;
		parsedClrChange = {
			from,
			...(to ? { to } : {}),
			transparent: Boolean(clrChange.clrToTransparent),
		};
	}
	let parsedWash: BakedEffectSpec['colorWash'];
	if (colorWash) {
		const c = parseRgb255(colorWash.color);
		if (!c || !Number.isFinite(colorWash.opacity)) return undefined;
		parsedWash = { color: c, opacity: Math.max(0, Math.min(1, colorWash.opacity)) };
	}
	return {
		...(typeof biLevel === 'number' && Number.isFinite(biLevel)
			? { biLevel: Math.max(0, Math.min(100, biLevel)) }
			: {}),
		...(grayscale ? { grayscale: true } : {}),
		brightness,
		contrast,
		...(saturation !== undefined && saturation !== 0 ? { saturation } : {}),
		...(parsedDuotone ? { duotone: parsedDuotone } : {}),
		...(parsedClrChange ? { clrChange: parsedClrChange } : {}),
		...(parsedWash ? { colorWash: parsedWash } : {}),
	};
}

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
	async function preparePicture(element: Extract<PptxElement, { type: 'image' | 'picture' }>) {
		const imageData = await source(element.imagePath, element.imageData, element);
		const effects = element.imageEffects;
		if (imageData && hasBakeablePictureEffects(effects)) {
			const spec = resolveBakedEffectSpec(effects!);
			const converted = spec && (await bakedSource(imageData, spec));
			if (converted)
				return {
					...element,
					imageData: converted,
					imageEffects:
						effects!.alphaModFix === undefined ? undefined : { alphaModFix: effects!.alphaModFix },
				};
			onUnsupportedEffect();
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
		let backgroundImage = slide.backgroundImage;
		if (backgroundImage?.startsWith('blob:')) {
			let href = backgrounds.get(backgroundImage);
			if (href === undefined) {
				href = await background(backgroundImage);
				backgrounds.set(backgroundImage, href);
			}
			backgroundImage = href;
		}
		return { ...slide, backgroundImage, elements: await prepare(slide.elements) };
	};
}

function clamp255(value: number): number {
	return Math.max(0, Math.min(255, Math.round(value)));
}

function applyBakedEffects(image: PdfImageResource, spec: BakedEffectSpec): PdfImageResource {
	const pixels = image.width * image.height;
	const { slope, intercept } = pictureLuminanceTransfer(spec.brightness, spec.contrast);
	const transfer = (value: number) => Math.floor(Math.max(0, Math.min(1, value)) * 255);
	const needRgb = Boolean(
		spec.duotone || spec.colorWash || (spec.biLevel === undefined && !spec.grayscale),
	);
	const data = new Uint8Array(needRgb ? pixels * 3 : pixels);
	let alphaBytes: Uint8Array | undefined;
	if (spec.clrChange?.transparent) {
		if (image.alpha && !image.alpha.filter && image.alpha.data.length === pixels) {
			alphaBytes = new Uint8Array(image.alpha.data);
		} else {
			alphaBytes = new Uint8Array(pixels).fill(255);
		}
	}
	const cutoff = spec.biLevel !== undefined ? (spec.biLevel * 255) / 100 : -1;
	const biLow = transfer(intercept);
	const biHigh = transfer(slope + intercept);
	const from = spec.clrChange?.from;
	const to = spec.clrChange?.to;
	const duo = spec.duotone;
	const wash = spec.colorWash;
	const satFactor = spec.saturation !== undefined ? Math.max(0, 1 + spec.saturation / 100) : 1;

	for (let pixel = 0, src = 0; pixel < pixels; pixel++, src += 3) {
		let r = image.data[src]!;
		let g = image.data[src + 1]!;
		let b = image.data[src + 2]!;
		if (
			from &&
			Math.abs(r - from[0]) <= 12 &&
			Math.abs(g - from[1]) <= 12 &&
			Math.abs(b - from[2]) <= 12
		) {
			if (spec.clrChange!.transparent && alphaBytes) {
				alphaBytes[pixel] = 0;
			} else if (to) {
				r = to[0];
				g = to[1];
				b = to[2];
			}
		}
		if (spec.biLevel !== undefined) {
			// PowerPoint thresholds gamma-encoded luminance and applies a:lum to the two output tones.
			const luminance = (2126 * r + 7152 * g + 722 * b) / 10000;
			const tone = luminance >= cutoff ? biHigh : biLow;
			if (duo) {
				const t = tone / 255;
				r = clamp255(duo[0][0] + (duo[1][0] - duo[0][0]) * t);
				g = clamp255(duo[0][1] + (duo[1][1] - duo[0][1]) * t);
				b = clamp255(duo[0][2] + (duo[1][2] - duo[0][2]) * t);
			} else if (wash) {
				r = tone;
				g = tone;
				b = tone;
			} else {
				data[pixel] = tone;
				continue;
			}
		} else {
			if (spec.brightness !== 0 || spec.contrast !== 0) {
				r = transfer((r / 255) * slope + intercept);
				g = transfer((g / 255) * slope + intercept);
				b = transfer((b / 255) * slope + intercept);
			}
			if (satFactor !== 1) {
				const hsl = rgbToHsl(r, g, b);
				const adjusted = hslToRgb(hsl.h, Math.min(1, hsl.s * satFactor), hsl.l);
				r = adjusted.r;
				g = adjusted.g;
				b = adjusted.b;
			}
			if (duo) {
				const t = (2126 * r + 7152 * g + 722 * b) / 2_550_000;
				r = clamp255(duo[0][0] + (duo[1][0] - duo[0][0]) * t);
				g = clamp255(duo[0][1] + (duo[1][1] - duo[0][1]) * t);
				b = clamp255(duo[0][2] + (duo[1][2] - duo[0][2]) * t);
			} else if (spec.grayscale) {
				const gray = clamp255((2126 * r + 7152 * g + 722 * b) / 10000);
				if (!wash) {
					data[pixel] = gray;
					continue;
				}
				r = gray;
				g = gray;
				b = gray;
			}
		}
		if (wash) {
			const op = wash.opacity;
			r = clamp255(r * (1 - op) + wash.color[0] * op);
			g = clamp255(g * (1 - op) + wash.color[1] * op);
			b = clamp255(b * (1 - op) + wash.color[2] * op);
		}
		data[src] = r;
		data[src + 1] = g;
		data[src + 2] = b;
	}
	return {
		...image,
		colorSpace: needRgb ? 'DeviceRGB' : 'DeviceGray',
		data,
		...(alphaBytes ? { alpha: { data: alphaBytes } } : {}),
	};
}
