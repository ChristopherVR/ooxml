/**
 * Forget every PowerPoint measurement that depends on which faces the page has.
 *
 * PowerPoint measures text on a canvas and caches the answers by CSS font: run tracking
 * (`text-metric-tracking.ts`, `text-design-tracking.ts`), paragraph baselines
 * (`paragraph-baseline.ts`), whether a family is installed (`font-settled.ts`), Symbol bullet
 * glyphs (`symbol-font-fallback.ts`) and WordArt glyph traces (`text-warp-glyph-trace.ts`). A
 * webfont that finishes loading fires `loadingdone`, which the tracking caches already follow;
 * host fonts (the `fonts` option, `fonts/host-fonts.ts`) are loaded before they are added and a
 * removed face fires nothing, so their change is announced with `FONT_SET_CHANGE_EVENT` instead.
 * {@link watchFontMeasurementCaches} drops every cache on that event, synchronously, before the
 * DOM settle passes (`text-tracking-settle.ts`, `paragraph-baseline-settle.ts`) run and before a
 * binding's next render, so what is measured next describes the faces now registered.
 *
 * @module render/font-measure-reset
 */
import { FONT_SET_CHANGE_EVENT } from '../../fonts/font-set-events';
import { resetInstalledFontCache } from './font-settled';
import { resetFontBoxCache } from './paragraph-baseline';
import { resetSymbolGlyphProbeCache } from './symbol-font-fallback';
import { resetDesignTrackingCache } from './text-design-tracking';
import { resetMetricTrackingCache } from './text-metric-tracking';
import { resetGlyphTraceCache } from './text-warp-glyph-trace';

/** Drop every cached canvas measurement keyed by font. Cheap; the next render measures again. */
export function resetFontMeasurementCaches(): void {
	resetMetricTrackingCache();
	resetDesignTrackingCache();
	resetFontBoxCache();
	resetInstalledFontCache();
	resetSymbolGlyphProbeCache();
	resetGlyphTraceCache();
}

const watched = new WeakSet<FontFaceSet>();

/**
 * Reset the caches whenever host fonts change in `set` (default: the page's `document.fonts`).
 * Idempotent per set; costs one listener.
 */
export function watchFontMeasurementCaches(set?: FontFaceSet | null): void {
	const fonts = set ?? (typeof document === 'undefined' ? undefined : document.fonts);
	if (!fonts || watched.has(fonts) || typeof fonts.addEventListener !== 'function') return;
	watched.add(fonts);
	fonts.addEventListener(FONT_SET_CHANGE_EVENT, resetFontMeasurementCaches);
}
