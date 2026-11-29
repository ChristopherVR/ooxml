/**
 * Small caps (`a:rPr/@cap="small"`) as PowerPoint draws them: each lowercase letter as its capital
 * at 0.8 of the run's size, everything else (capitals, spaces, digits, punctuation) at full size,
 * in the font's own capitals. CSS `font-variant-caps: small-caps` draws the font's small-cap
 * glyphs or the browser's synthesis instead, at another size and width, so lines broke elsewhere.
 *
 * A small-caps run keeps its own span at its full size, and its text is drawn as nested parts
 * (the `ScriptFontPiece` shape every binding already renders in place of a run's text), each with
 * its own letter-spacing and the lowercase ones as capitals at the reduced size. The text of each
 * part is its source text, capitalised with `text-transform`, so an editor or a reader of the DOM
 * still sees what the deck says. Which letters shrink, by how much, and how the decoration is
 * drawn is the core's (`pptx/editor/render/small-caps-parts`, on `powerPointSmallCapsRuns`, which
 * the SVG exporter shares); this module adds the browser's letter-spacing.
 *
 * @module render/text-run-small-caps
 */
import type { TextSegment } from 'ooxml-core/pptx';
import type {
	PartTracker,
	SmallCapsTextPiece,
} from 'ooxml-core/pptx/editor/render/small-caps-parts';
import {
	lineThroughStyle,
	nestRunSmallCaps as nestRunParts,
	nestSmallCaps as nestParts,
	smallCapsTextPieces as textPieces,
	withoutLineThrough,
} from 'ooxml-core/pptx/editor/render/small-caps-parts';

import { loadSmallCapsEditor } from './small-caps-editor';
import type { RunFontSpec } from './text-metric-tracking';
import {
	resolveFontAscentPx,
	resolveMetricTrackingPx,
	resolvePairKerningPx,
} from './text-metric-tracking';
import type { RunStyle } from './text-run-style';
import type { ScriptFontPiece } from './text-script-fonts';
import { trackingPendingStyle } from './text-tracking-settle';

export { lineThroughStyle, withoutLineThrough, type SmallCapsTextPiece };

/** PowerPoint's metric tracking, as shape text adds it to each part. */
const tracker: PartTracker = {
	tracking: resolveMetricTrackingPx,
	pending: trackingPendingStyle,
	kerning: resolvePairKerningPx,
	ascent: resolveFontAscentPx,
};

/**
 * The small-caps parts of `text` in `font` (core `smallCapsTextPieces`), with the authored spacing
 * and, unless `track` is off (table cells), PowerPoint's metric tracking.
 */
export function smallCapsTextPieces(
	text: string,
	font: RunFontSpec,
	authoredPx: number,
	baseline: number | undefined,
	track = true,
	/** The run is kerned: kern the pair across each part boundary as PowerPoint does. */
	kern = false,
): SmallCapsTextPiece[] {
	return textPieces(text, font, authoredPx, baseline, track ? tracker : undefined, kern);
}

/**
 * The content of a small-caps run as nested parts (core `nestSmallCaps`), rendered by every
 * binding inside the run's own span in place of its text.
 */
// Declared as functions: `small-caps-editor` (which this module imports) reads them as it loads.
export function nestSmallCaps(
	pieces: readonly ScriptFontPiece[],
	font: RunFontSpec,
	authoredPx: number,
	baseline: number | undefined,
	lineThrough: RunStyle | undefined,
	track = true,
): ScriptFontPiece[] {
	return nestParts(pieces, font, authoredPx, baseline, lineThrough, track ? tracker : undefined);
}

/**
 * Draw a run (a piece of a segment: one word or gap, a ruby base) in small caps (core
 * `nestRunSmallCaps`), and start loading the editors' small caps helper when it is.
 */
export function nestRunSmallCaps(
	run: Parameters<typeof nestRunParts>[0],
	font: RunFontSpec,
	segmentStyle: TextSegment['style'],
): void {
	if (nestRunParts(run, font, segmentStyle, tracker)) {
		// The module touches no DOM until an editor calls it, so this is safe outside a browser.
		void loadSmallCapsEditor();
	}
}
