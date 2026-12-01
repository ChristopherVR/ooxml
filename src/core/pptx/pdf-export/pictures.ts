import {
	parseColor,
	pdfDataPictureResource,
	pdfPictureResource,
	type PdfImageResource,
} from '../../pdf/write';
import { pictureLuminanceTransfer } from '../../drawingml/picture-effects';
import { safeZipPath } from '../../opc/zip-headers';
import type { PptxElement, PptxImageEffects, PptxSlide } from '../core/types';

/** Reads raster bytes from an archive-relative part path. */
export type PptxPdfImageLoader = (path: string) => Promise<ArrayBuffer | undefined>;

/** Whether `effects` includes a pixel-level color transform that PDF export can bake. */
export function hasBakeablePictureEffects(effects: PptxImageEffects | undefined): boolean {
	if (!effects) return false;
	return (
		(typeof effects.biLevel === 'number' && Number.isFinite(effects.biLevel)) ||
		effects.grayscale === true ||
		effects.lum !== undefined ||
		effects.duotone !== undefined ||
		effects.clrChange !== undefined
	);
}

interface BakedEffectSpec {
	biLevel?: number;
	grayscale?: boolean;
	brightness: number;
	contrast: number;
	duotone?: readonly [readonly [number, number, number], readonly [number, number, number]];
	clrChange?: {
		from: readonly [number, number, number];
		to?: readonly [number, number, number];
		transparent: boolean;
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
		duotone,
		clrChange,
		...other
	} = effects;
	if (!Object.values(other).every((value) => value === undefined)) return undefined;
	const brightness = (lum?.bright ?? 0) / 100;
	const contrast = (lum?.contrast ?? 0) / 100;
	if (!Number.isFinite(brightness) || !Number.isFinite(contrast)) return undefined;
	if (Math.abs(brightness) > 1 || Math.abs(contrast) > 1) return undefined;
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
	return {
		...(typeof biLevel === 'number' && Number.isFinite(biLevel)
			? { biLevel: Math.max(0, Math.min(100, biLevel)) }
			: {}),
		...(grayscale ? { grayscale: true } : {}),
		brightness,
		contrast,
		...(parsedDuotone ? { duotone: parsedDuotone } : {}),
		...(parsedClrChange ? { clrChange: parsedClrChange } : {}),
	};
}

/** Resolve lazily loaded pictures without editing the source presentation. */
export function presentationPictures(
	load: PptxPdfImageLoader | undefined,
	images: Map<string, PdfImageResource>,
	onUnsupportedEffect: () => void,
): (slide: PptxSlide) => Promise<PptxSlide> {
	const paths = new Map<string, string | undefined>();
	const effectPictures = new Map<string, Map<string, string>>();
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
		const imageData = await source(element.imagePath, element.imageData);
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

function clamp255(value: number): number {
	return Math.max(0, Math.min(255, Math.round(value)));
}

function applyBakedEffects(image: PdfImageResource, spec: BakedEffectSpec): PdfImageResource {
	const pixels = image.width * image.height;
	const { slope, intercept } = pictureLuminanceTransfer(spec.brightness, spec.contrast);
	const transfer = (value: number) => Math.floor(Math.max(0, Math.min(1, value)) * 255);
	const needRgb = Boolean(spec.duotone || (spec.biLevel === undefined && !spec.grayscale));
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
				data[src] = clamp255(duo[0][0] + (duo[1][0] - duo[0][0]) * t);
				data[src + 1] = clamp255(duo[0][1] + (duo[1][1] - duo[0][1]) * t);
				data[src + 2] = clamp255(duo[0][2] + (duo[1][2] - duo[0][2]) * t);
			} else {
				data[pixel] = tone;
			}
			continue;
		}
		if (spec.brightness !== 0 || spec.contrast !== 0) {
			r = transfer((r / 255) * slope + intercept);
			g = transfer((g / 255) * slope + intercept);
			b = transfer((b / 255) * slope + intercept);
		}
		if (duo) {
			const t = (2126 * r + 7152 * g + 722 * b) / 2_550_000;
			data[src] = clamp255(duo[0][0] + (duo[1][0] - duo[0][0]) * t);
			data[src + 1] = clamp255(duo[0][1] + (duo[1][1] - duo[0][1]) * t);
			data[src + 2] = clamp255(duo[0][2] + (duo[1][2] - duo[0][2]) * t);
		} else if (spec.grayscale) {
			data[pixel] = clamp255((2126 * r + 7152 * g + 722 * b) / 10000);
		} else {
			data[src] = r;
			data[src + 1] = g;
			data[src + 2] = b;
		}
	}
	return {
		...image,
		colorSpace: needRgb ? 'DeviceRGB' : 'DeviceGray',
		data,
		...(alphaBytes ? { alpha: { data: alphaBytes } } : {}),
	};
}
