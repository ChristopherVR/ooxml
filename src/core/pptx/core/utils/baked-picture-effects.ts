// The picture colour effects (`a:blip` children) that can be baked into the pixels of a decoded
// raster: grey scale, black and white, brightness and contrast, saturation, duotone, colour change
// and colour wash. The PDF export bakes a picture's effects this way, and the loader bakes a
// background picture's (a part's own or the theme's), so every renderer paints the same pixels.
import type { BakedEffectSpec } from '../../../drawingml/picture-bake';
import { parseColor } from '../../../pdf/write/pdf-svg-style';
import type { PptxImageEffects } from '../types';

export {
	applyBakedEffects,
	type BakeableRaster,
	type BakedEffectSpec,
} from '../../../drawingml/picture-bake';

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
