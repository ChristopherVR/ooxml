// The picture colour effects (`a:blip` children) that can be baked into the pixels of a decoded
// raster: grey scale, black and white, brightness and contrast, saturation, duotone, colour change
// and colour wash. The PDF export bakes a picture's effects this way, and the loader bakes a theme
// background picture's (`p:bgRef` into an `a:blipFill`), so every renderer paints the same pixels.
import { hslToRgb, rgbToHsl } from '../../../color/color-primitives';
import { pictureLuminanceTransfer } from '../../../drawingml/picture-effects';
import { parseColor } from '../../../pdf/write/pdf-svg-style';
import type { PptxImageEffects } from '../types';

/** 8-bit RGB samples with an optional alpha plane, as a decoder returns them. */
export interface BakeableRaster {
	width: number;
	height: number;
	data: Uint8Array;
	alpha?: { data: Uint8Array; filter?: 'FlateDecode' };
	colorSpace?: string;
}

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

export interface BakedEffectSpec {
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

export function resolveBakedEffectSpec(effects: PptxImageEffects): BakedEffectSpec | undefined {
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

function clamp255(value: number): number {
	return Math.max(0, Math.min(255, Math.round(value)));
}

export function applyBakedEffects<T extends BakeableRaster>(
	image: T,
	spec: BakedEffectSpec,
): T & { colorSpace: 'DeviceRGB' | 'DeviceGray' } {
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
