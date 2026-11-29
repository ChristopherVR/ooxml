/**
 * Text widths at a font's exact size, for the products that break lines themselves (Word's
 * pages, Visio's shapes). Browsers do not measure a font at the size they are asked for: Chromium
 * rounds `14.666666666666666px` (11 pt) down to 14.66 px, 0.045% narrow, enough to keep one more
 * word on a line than Word (#445), and Firefox caps every font at 2000 px. So text is measured
 * once at {@link REFERENCE_FONT_PX}, divided by the size the browser actually drew it at, and
 * scaled: advances are linear in the size, and at this size no rounding shows.
 *
 * It also measures without ligatures, which Word applies only when a run asks for them (#444).
 * A canvas has no ligature selector: `textRendering = 'optimizeSpeed'` turns off the standard,
 * contextual, discretionary and historical ligatures (what `font-variant-ligatures: none` does)
 * in Chromium and WebKit, and Firefox ignores it, so a probe per face checks the canvas against a
 * span before trusting it, and a span measures where it does not hold.
 *
 * @module fonts/reference-measure
 */

/** The size text is measured at: 2048 px is exact for 2048-unit TrueType fonts (#383). */
export const REFERENCE_FONT_PX = 2048;

/** The part of a 2D canvas context measuring needs; a worker's OffscreenCanvas has it too. */
export interface ReferenceMeasureContext {
	font: string;
	fontKerning?: string;
	textRendering?: string;
	measureText(text: string): { width: number };
}

export interface ReferenceMeasureOptions {
	/** `font-kerning`; the browser's default (`auto`) when omitted. */
	kerning?: 'auto' | 'normal' | 'none';
	/** A `font-variant-ligatures` value; the browser's default ligatures apply when omitted. */
	ligatures?: string;
}

export interface ReferenceTextMeasurer {
	/** The size (px) the browser draws a {@link REFERENCE_FONT_PX} font at: 2000 in Firefox. */
	readonly referencePx: number;
	/**
	 * The width of `text` per px of font size (multiply by the size). `fontAt` gives the CSS font
	 * shorthand at a size in px.
	 */
	widthPerPx(
		text: string,
		fontAt: (sizePx: number) => string,
		options?: ReferenceMeasureOptions,
	): number;
	/**
	 * The width of `text` in the CSS font `font` as the browser lays it out at that size, for
	 * DOM text the browser draws itself (on Linux Chromium hints small sizes to whole pixels).
	 */
	widthAt(text: string, font: string, options?: ReferenceMeasureOptions): number;
}

/** Pairs most Latin fonts with ligatures join: one of them shows whether a canvas drops them. */
const LIGATURE_PROBE = 'ffi ffl ff fi fl ft fb fh fj fk tt ti tf st ct Th';
/** A span's width is in 1/64 px layout units. */
const SPAN_TOLERANCE_PX = 1 / 32;

/**
 * A measurer over `context`. `doc` supplies the span that measures what a canvas cannot (chosen
 * ligatures and every ligature-free width where `optimizeSpeed` does not hold);
 * without it the canvas measures everything.
 */
export function createReferenceTextMeasurer(
	context: ReferenceMeasureContext,
	doc?: Document,
): ReferenceTextMeasurer {
	let referencePx: number | undefined;
	// Whether `optimizeSpeed` drops ligatures in this engine, once a face has shown it either way.
	let canvasDropsLigatures: boolean | undefined;
	const faces = new Map<string, boolean>();
	const hasFontKerning = 'fontKerning' in context;
	const hasTextRendering = 'textRendering' in context;
	let lastFont: string | undefined;
	let lastKerning: string | undefined;
	let lastTextRendering: string | undefined;
	const canvasWidth = (text: string, font: string, kerning: string, noLigatures: boolean) => {
		if (lastFont !== font) {
			context.font = font;
			lastFont = font;
		}
		if (hasFontKerning && lastKerning !== kerning) {
			context.fontKerning = kerning;
			lastKerning = kerning;
		}
		const rendering = noLigatures ? 'optimizeSpeed' : 'auto';
		if (hasTextRendering && lastTextRendering !== rendering) {
			context.textRendering = rendering;
			lastTextRendering = rendering;
		}
		return context.measureText(text).width;
	};
	const spanWidth = (text: string, font: string, options: ReferenceMeasureOptions) => {
		const span = doc!.createElement('span');
		span.style.cssText =
			'position:fixed;left:-100000px;top:0;visibility:hidden;display:inline-block;white-space:pre;padding:0;border:0;margin:0;letter-spacing:0;text-transform:none';
		span.style.font = font;
		span.style.fontKerning = options.kerning ?? 'auto';
		if (options.ligatures !== undefined) span.style.fontVariantLigatures = options.ligatures;
		span.textContent = text;
		doc!.body.append(span);
		try {
			return span.getBoundingClientRect().width;
		} finally {
			span.remove();
		}
	};
	const dropsLigatures = (font: string): boolean => {
		if (canvasDropsLigatures !== undefined) return canvasDropsLigatures;
		if (!('textRendering' in context)) return (canvasDropsLigatures = false);
		const known = faces.get(font);
		if (known !== undefined) return known;
		const none = spanWidth(LIGATURE_PROBE, font, { kerning: 'none', ligatures: 'none' });
		const fast = canvasWidth(LIGATURE_PROBE, font, 'none', true);
		const holds = Math.abs(fast - none) <= SPAN_TOLERANCE_PX;
		if (!holds) canvasDropsLigatures = false;
		// The face joins a probe pair and the canvas undid it: the engine honours optimizeSpeed.
		else if (Math.abs(canvasWidth(LIGATURE_PROBE, font, 'none', false) - none) > SPAN_TOLERANCE_PX)
			canvasDropsLigatures = true;
		if (faces.size >= 256) faces.delete(faces.keys().next().value!);
		faces.set(font, holds);
		return holds;
	};
	return {
		get referencePx() {
			if (referencePx !== undefined) return referencePx;
			const probe = 'MMMMMMMMMM';
			const small = canvasWidth(probe, '1000px serif', 'none', false);
			const large = canvasWidth(probe, `${REFERENCE_FONT_PX}px serif`, 'none', false);
			const drawn = small > 0 && large > 0 ? Math.round((large / small) * 1000) : NaN;
			referencePx = Number.isFinite(drawn) && drawn < REFERENCE_FONT_PX ? drawn : REFERENCE_FONT_PX;
			return referencePx;
		},
		widthPerPx(text, fontAt, options = {}) {
			return this.widthAt(text, fontAt(REFERENCE_FONT_PX), options) / this.referencePx;
		},
		widthAt(text, font, options = {}) {
			const kerning = options.kerning ?? 'auto';
			const none = options.ligatures === 'none';
			const span =
				doc?.body !== undefined &&
				doc.body !== null &&
				((options.ligatures !== undefined && !none) || (none && !dropsLigatures(font)));
			return span ? spanWidth(text, font, options) : canvasWidth(text, font, kerning, none);
		},
	};
}
