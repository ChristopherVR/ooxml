import {
	createFakeMeasurer,
	cssFontStack,
	ligatureCss,
	type LayoutFontSpec,
	type TextMeasurer,
} from 'ooxml-core/docx/layout';
import { smallCapsRuns } from 'ooxml-core/docx/ui';
import { usesSyntheticItalic } from './print-font-style';
import { typoLineGapEm } from 'ooxml-core/text';
import {
	createReferenceTextMeasurer,
	REFERENCE_FONT_PX,
	type ReferenceTextMeasurer,
} from '../fonts/reference-measure';

export interface CanvasMeasurerOptions {
	/**
	 * Measure widths at the drawn size, as the browser lays DOM text out, instead of Word's exact
	 * widths. For spans the browser draws itself (the editing view's scaled text), which must
	 * match its layout even where it hints advances to whole pixels (Linux Chromium).
	 */
	drawnWidths?: boolean;
}

/**
 * Browser measurer backed by an offscreen `<canvas>` 2D context. Falls back to
 * the fake measurer's formula if no canvas is available (SSR, jsdom without
 * canvas support), so callers never need to branch on environment.
 */
export function createCanvasMeasurer(options: CanvasMeasurerOptions = {}): TextMeasurer {
	let context: CanvasRenderingContext2D | null | undefined;
	let reference: ReferenceTextMeasurer | undefined;
	const widthCache = new Map<string, number>();
	const metricCache = new Map<string, { ascent: number; height: number }>();
	const fallback = createFakeMeasurer();
	const ctx = (): CanvasRenderingContext2D | null => {
		if (context !== undefined) return context;
		try {
			context =
				typeof document === 'undefined' ? null : document.createElement('canvas').getContext('2d');
		} catch {
			context = null;
		}
		return context;
	};
	// Widths and metrics are measured at a reference size and scaled (fonts/reference-measure).
	// The browser rounds a font's ascender, descender and line box to whole pixels: at 100 px that
	// cost Century Gothic 0.6% of its line height (1.22 em for Word's 1.2261), enough to fit one
	// more line on a page than Word (#383). Text measured at its own size comes back narrow: Chromium
	// measures 11 pt (14.6667 px) at 14.66 px (#445).
	const measure = (c: CanvasRenderingContext2D) =>
		(reference ??= createReferenceTextMeasurer(c, document));
	const fontString = (font: LayoutFontSpec, sizePx = font.sizePx) =>
		`${font.italic && (options.drawnWidths || !usesSyntheticItalic(font.family, font.bold, font.italic)) ? 'italic ' : ''}${font.bold ? 'bold ' : ''}${sizePx}px ${cssFontStack(font.family, font.fallback)}`;
	const metricsOf = (c: CanvasRenderingContext2D, font: LayoutFontSpec) => {
		// Measure a reference size once per face. Canvas rounds the ascender and descender
		// separately and doesn't include the font's line gap; the span's line box does. That gap is
		// the typographic one for a font with USE_TYPO_METRICS, split above and below the text, and
		// otherwise the hhea leading the Windows metrics leave out, which Word puts all above the
		// ascent (#382: Times New Roman and Arial first lines sat up to 1.6 pt high with it split).
		const key = fontString(font, REFERENCE_FONT_PX);
		const cached = metricCache.get(key);
		if (cached) return cached;
		c.font = key;
		const measured = c.measureText('Mg');
		// Firefox draws the reference size at 2000 px.
		const referencePx = measure(c).referencePx;
		const ascent = measured.fontBoundingBoxAscent ?? referencePx * 0.95;
		const fontBox = ascent + (measured.fontBoundingBoxDescent ?? referencePx * 0.27);
		const span = document.createElement('span');
		span.style.cssText =
			'position:fixed;visibility:hidden;display:inline-block;padding:0;border:0;margin:0';
		span.style.font = key;
		span.style.lineHeight = 'normal';
		span.textContent = 'Mg';
		document.body?.append(span);
		let height: number;
		try {
			height = span.getBoundingClientRect().height || fontBox;
		} finally {
			span.remove();
		}
		const gap = height - fontBox;
		const above = typoLineGapEm(font.family) > 0 ? gap / 2 : gap;
		const metrics = {
			ascent: (ascent + above) / referencePx,
			height: height / referencePx,
		};
		if (metricCache.size >= 256) metricCache.delete(metricCache.keys().next().value!);
		metricCache.set(key, metrics);
		return metrics;
	};
	const measurer: TextMeasurer = {
		widthOf(text, font) {
			const c = ctx();
			if (!c) return fallback.widthOf(text, font);
			// Word draws small caps as capitals at 0.8 of the size (#450), not as the browser's
			// small-cap glyphs or synthesized capitals, so each piece is measured as capitals.
			if (font.smallCaps)
				return smallCapsRuns(text, font.sizePx).reduce(
					(sum, run) =>
						sum + measurer.widthOf(run.text, { ...font, sizePx: run.sizePx, smallCaps: false }),
					0,
				);
			const key = `${fontString(font)}\u0000${font.kerning ?? 'auto'}\u0000${font.ligatures ?? 'auto'}\u0000${font.smallCaps ?? false}\u0000${text}`;
			const cached = widthCache.get(key);
			if (cached !== undefined) return cached;
			const shaping = {
				kerning: font.kerning ?? 'auto',
				// Word joins no ligatures unless a run asks for them (w14:ligatures, #444).
				ligatures:
					font.ligatures === undefined || font.ligatures === 'none'
						? 'none'
						: ligatureCss(font.ligatures),
			} as const;
			const width = options.drawnWidths
				? measure(c).widthAt(text, fontString(font), shaping)
				: measure(c).widthPerPx(text, (sizePx) => fontString(font, sizePx), shaping) * font.sizePx;
			if (widthCache.size >= 20000) widthCache.delete(widthCache.keys().next().value!);
			widthCache.set(key, width);
			return width;
		},
		ascentOf(font) {
			const c = ctx();
			if (!c) return fallback.lineHeightOf(font) * 0.8;
			return metricsOf(c, font).ascent * font.sizePx;
		},
		lineHeightOf(font) {
			const c = ctx();
			if (!c) return fallback.lineHeightOf(font);
			return metricsOf(c, font).height * font.sizePx;
		},
	};
	return measurer;
}
