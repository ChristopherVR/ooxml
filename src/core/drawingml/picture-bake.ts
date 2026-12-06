// The picture colour effects (`a:blip` children) that can be baked into the pixels of a decoded
// raster: grey scale, black and white, brightness and contrast, saturation, duotone, colour change
// and colour wash. Shared by the PowerPoint and Word PDF exports and the PowerPoint loader, so every
// renderer paints the same pixels. DOM-free.
import { hslToRgb, rgbToHsl } from '../color/color-primitives';
import { pictureLuminanceTransfer, type DrawingPictureEffect } from './picture-effects';
import type { DrawingColor } from './types';

/** 8-bit RGB samples with an optional alpha plane, as a decoder returns them. */
export interface BakeableRaster {
	width: number;
	height: number;
	data: Uint8Array;
	alpha?: { data: Uint8Array; filter?: 'FlateDecode' };
	colorSpace?: string;
}

/** Whether `effects` includes a pixel-level color transform that PDF export can bake. */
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

/** `#rrggbb` or `rrggbb` as 0-255 channels. */
function hexChannels(hex: string | undefined): readonly [number, number, number] | undefined {
	const match = /^#?([0-9a-f]{6})$/i.exec(hex ?? '');
	if (!match) return undefined;
	const value = Number.parseInt(match[1]!, 16);
	return [(value >> 16) & 255, (value >> 8) & 255, value & 255];
}

/**
 * The bake of a picture's ordered `a:blip` effects, or undefined when one of them cannot be baked
 * (or there is nothing to bake). `alphaModFix`, Word's cached artistic effects (whose bitmap is
 * already the effected picture) and extension lists are left to the painter. `color` resolves a
 * DrawingML colour through the document theme to `#rrggbb`.
 */
export function pictureEffectBakeSpec(
	effects: readonly DrawingPictureEffect[] | undefined,
	color: (value: DrawingColor) => string | undefined,
): BakedEffectSpec | undefined {
	let brightness = 0;
	let contrast = 0;
	const spec: Omit<BakedEffectSpec, 'brightness' | 'contrast'> = {};
	let baked = false;
	for (const effect of effects ?? []) {
		if (effect.kind === 'alphaModFix' || (effect.kind === 'artistic' && effect.baked)) continue;
		if (effect.kind === 'unsupported' && effect.name === 'extLst') continue;
		if (effect.kind === 'grayscale') spec.grayscale = true;
		else if (effect.kind === 'luminance') {
			brightness += effect.brightness ?? 0;
			contrast += effect.contrast ?? 0;
		} else if (effect.kind === 'standard' && effect.name === 'biLevel')
			spec.biLevel = Math.max(0, Math.min(100, (effect.values?.threshold ?? 0.5) * 100));
		else if (effect.kind === 'standard' && effect.name === 'duotone') {
			const [first, second] = (effect.colors ?? []).map((value) => hexChannels(color(value)));
			if (!first || !second) return undefined;
			spec.duotone = [first, second];
		} else if (effect.kind === 'standard' && effect.name === 'clrChange') {
			const [fromColor, toColor] = effect.colors ?? [];
			const from = fromColor && hexChannels(color(fromColor));
			const to = toColor && hexChannels(color(toColor));
			const transparent = Boolean(toColor && isTransparent(toColor));
			if (!from || (!to && !transparent)) return undefined;
			spec.clrChange = { from, ...(to && !transparent ? { to } : {}), transparent };
		} else return undefined;
		baked = true;
	}
	if (!baked || Math.abs(brightness) > 1 || Math.abs(contrast) > 1) return undefined;
	return { ...spec, brightness, contrast };
}

/** A `clrTo` colour with `a:alpha val="0"`: Set Transparent Color. */
function isTransparent(value: DrawingColor): boolean {
	return value.transforms.some(
		(transform) => transform.name === 'alpha' && Number(transform.value) === 0,
	);
}
