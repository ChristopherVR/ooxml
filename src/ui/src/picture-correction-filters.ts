// How the Corrections and Color settings of a picture (sharpness, brightness and contrast, colour
// tone and saturation) are drawn, for every Office type. PowerPoint applies them as live filters,
// Word draws them into the image it saves (`picture-look-bake.ts`).

/** The settings in the units of the `a14` elements that carry them. */
export interface PictureCorrections {
	sharpenSoften?: { amount?: number | undefined } | undefined;
	brightnessContrast?: { bright?: number | undefined; contrast?: number | undefined } | undefined;
	colorTemperature?: { colorTemp?: number | undefined } | undefined;
	colorSaturation?: { sat?: number | undefined } | undefined;
}

/** Clamp a number to the inclusive `[lo, hi]` range. */
function clamp(v: number, lo: number, hi: number): number {
	return v < lo ? lo : v > hi ? hi : v;
}

/** Neutral colour temperature, in Kelvin (`a14:colorTemperature/@colorTemp`). */
const NEUTRAL_COLOR_TEMP_K = 6500;
/** Kelvin distance from neutral treated as the "fully warm/cool" endpoint. */
const COLOR_TEMP_RANGE_K = 5000;

/**
 * CSS approximation for `a14:colorTemperature`: warmer than neutral (a lower
 * Kelvin value) adds a sepia tint and rotates hue toward orange; cooler than
 * neutral (a higher Kelvin value) rotates hue toward blue. There is no exact
 * CSS filter for a colour-temperature shift, so this is a visual
 * approximation, not a colour-managed conversion.
 */
function buildColorTemperatureCss(colorTempK: number): string | undefined {
	const diff = colorTempK - NEUTRAL_COLOR_TEMP_K;
	if (diff === 0) {
		return undefined;
	}
	const strength = clamp(Math.abs(diff) / COLOR_TEMP_RANGE_K, 0, 1);
	if (diff < 0) {
		// Warmer: sepia + a small negative hue-rotate biases the sepia toward
		// orange rather than its default brown.
		const sepiaPct = Math.round(strength * 40);
		const hueDeg = Math.round(strength * 15);
		return `sepia(${sepiaPct}%) hue-rotate(-${hueDeg}deg)`;
	}
	// Cooler: rotate hue toward blue.
	const hueDeg = Math.round(strength * 20);
	return `hue-rotate(${hueDeg}deg) saturate(${100 + Math.round(strength * 10)}%)`;
}

/**
 * CSS filter functions for `effects`. Sharpening is not among them: it needs the SVG primitive of
 * `sharpenFilterMarkup`.
 */
export function correctionFilterTokens(effects: PictureCorrections): string[] {
	const tokens: string[] = [];

	if (effects.brightnessContrast) {
		const { bright, contrast } = effects.brightnessContrast;
		if (typeof bright === 'number' && bright !== 0) {
			tokens.push(`brightness(${Math.max(0, 1 + bright / 100000)})`);
		}
		if (typeof contrast === 'number' && contrast !== 0) {
			tokens.push(`contrast(${Math.max(0, 1 + contrast / 100000)})`);
		}
	}

	if (typeof effects.colorSaturation?.sat === 'number') {
		// sat: 100000 = neutral (100%), 0 = grayscale, 400000 = max (400%).
		tokens.push(`saturate(${Math.max(0, effects.colorSaturation.sat / 100000)})`);
	}

	if (typeof effects.colorTemperature?.colorTemp === 'number') {
		const temperatureCss = buildColorTemperatureCss(effects.colorTemperature.colorTemp);
		if (temperatureCss) {
			tokens.push(temperatureCss);
		}
	}

	const sharpenSoftenAmount = effects.sharpenSoften?.amount;
	if (typeof sharpenSoftenAmount === 'number' && sharpenSoftenAmount < 0) {
		// Soften: a small CSS blur. -100000 (fully softened) maps to a 3px blur,
		// a deliberately gentle ceiling since this runs on top of the picture's
		// full-resolution bitmap rather than a thumbnail.
		const strength = clamp(Math.abs(sharpenSoftenAmount) / 100000, 0, 1);
		tokens.push(`blur(${(strength * 3).toFixed(2)}px)`);
	}

	return tokens;
}

/**
 * Build a `feConvolveMatrix` kernel that blends the identity kernel with a
 * 4-neighbour unsharp-mask kernel by `strength` (0..1). The kernel's terms
 * always sum to 1 regardless of strength, which keeps the correction from
 * darkening or brightening the image as a side effect of sharpening it.
 */
function buildSharpenKernel(strength: number): string {
	const edge = (-strength).toFixed(4);
	const center = (1 + 4 * strength).toFixed(4);
	return `0 ${edge} 0 ${edge} ${center} ${edge} 0 ${edge} 0`;
}

/** The SVG primitive of a positive `a14:sharpenSoften` amount. */
export function sharpenFilterMarkup(amount: number): string {
	const strength = clamp(amount / 100000, 0, 1);
	return `<feConvolveMatrix order="3" kernelMatrix="${buildSharpenKernel(strength)}" preserveAlpha="true"/>`;
}
