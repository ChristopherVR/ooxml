/**
 * Text widths at a font's exact size, for the products that break lines themselves (Word's
 * pages, Visio's shapes). Browsers do not measure a font at the size they are asked for: Chromium
 * rounds `14.666666666666666px` (11 pt) down to 14.66 px, 0.045% narrow, enough to keep one more
 * word on a line than Word (#445), and Firefox caps every font at 2000 px. So text is measured
 * once at {@link REFERENCE_FONT_PX}, divided by the size the browser actually drew it at, and
 * scaled: advances are linear in the size, and at this size no rounding shows.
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
	/** A `font-variant-ligatures` value, measured with a span; the browser's default when omitted. */
	ligatures?: string;
	smallCaps?: boolean;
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
}

/**
 * A measurer over `context`. `doc` supplies the span that measures what a canvas cannot (chosen
 * ligatures, small caps); without it the canvas measures everything.
 */
export function createReferenceTextMeasurer(
	context: ReferenceMeasureContext,
	doc?: Document,
): ReferenceTextMeasurer {
	let referencePx: number | undefined;
	const canvasWidth = (text: string, font: string, kerning: string) => {
		context.font = font;
		if ('fontKerning' in context) context.fontKerning = kerning;
		return context.measureText(text).width;
	};
	const spanWidth = (text: string, font: string, options: ReferenceMeasureOptions) => {
		const span = doc!.createElement('span');
		span.style.cssText =
			'position:fixed;left:-100000px;top:0;visibility:hidden;display:inline-block;white-space:pre;padding:0;border:0;margin:0;letter-spacing:0;text-transform:none';
		span.style.font = font;
		span.style.fontKerning = options.kerning ?? 'auto';
		if (options.ligatures !== undefined) span.style.fontVariantLigatures = options.ligatures;
		if (options.smallCaps) span.style.fontVariantCaps = 'small-caps';
		span.textContent = text;
		doc!.body.append(span);
		try {
			return span.getBoundingClientRect().width;
		} finally {
			span.remove();
		}
	};
	return {
		get referencePx() {
			if (referencePx !== undefined) return referencePx;
			const probe = 'MMMMMMMMMM';
			const small = canvasWidth(probe, '1000px serif', 'none');
			const large = canvasWidth(probe, `${REFERENCE_FONT_PX}px serif`, 'none');
			const drawn = small > 0 && large > 0 ? Math.round((large / small) * 1000) : NaN;
			referencePx = Number.isFinite(drawn) && drawn < REFERENCE_FONT_PX ? drawn : REFERENCE_FONT_PX;
			return referencePx;
		},
		widthPerPx(text, fontAt, options = {}) {
			const font = fontAt(REFERENCE_FONT_PX);
			const span =
				doc?.body !== undefined &&
				doc.body !== null &&
				(options.smallCaps || options.ligatures !== undefined);
			const width = span
				? spanWidth(text, font, options)
				: canvasWidth(text, font, options.kerning ?? 'auto');
			return width / this.referencePx;
		},
	};
}
