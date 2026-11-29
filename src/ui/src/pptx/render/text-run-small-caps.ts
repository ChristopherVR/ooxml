/**
 * Small caps (`a:rPr/@cap="small"`) as PowerPoint draws them: each lowercase letter as its capital
 * at 0.8 of the run's size, everything else (capitals, spaces, digits, punctuation) at full size,
 * in the font's own capitals. CSS `font-variant-caps: small-caps` draws the font's small-cap
 * glyphs or the browser's synthesis instead, at another size and width, so lines broke elsewhere.
 *
 * The run is cut into sibling pieces, each with its own style, before the per-word metric split,
 * so the bindings that render one span per run (Vue, Angular, Svelte, vanilla) draw it without
 * wiring of their own; React, which re-joins a segment into one span, nests the same pieces
 * ({@link smallCapsTextPieces}). The text of each piece is its source text: a piece is capitalised
 * with `text-transform`, so an editor or a reader of the DOM still sees what the deck says. Which
 * letters shrink, and by how much, is the core's rule (`powerPointSmallCapsRuns`), shared with
 * the SVG exporter.
 *
 * @module render/text-run-small-caps
 */
import type { TextSegment } from 'ooxml-core/pptx';
import { powerPointSmallCapsRuns, powerPointSmallCapsScale } from 'ooxml-core/pptx';

import type { RunFontSpec } from './text-metric-tracking';
import { resolveMetricTrackingPx } from './text-metric-tracking';
import { authoredLetterSpacingPx, pieceLetterSpacing } from './text-run-spacing';
import type { RunStyle } from './text-run-style';
import { trackingPendingStyle } from './text-tracking-settle';

/** One piece of a small-caps run's text, with how it is drawn inside the run. */
export interface SmallCapsTextPiece {
	/** The source text of the piece. */
	text: string;
	/** Offsets of the piece in the run's text. */
	from: number;
	to: number;
	/** Set on a lowercase piece: the scale of its size (0.8, or 1 in a script run). */
	smallCapsScale?: number;
	/** The font the piece paints with, for its metric tracking. */
	font: RunFontSpec;
	/** Authored `a:rPr/@spc` for the piece, px (PowerPoint scales it with a small piece). */
	authoredPx: number;
	/**
	 * The piece's own style inside the run: a lowercase piece's size relative to the run's
	 * (`em`) and `text-transform`, and every piece's letter-spacing.
	 */
	style: RunStyle;
}

/**
 * The small-caps pieces of `text` drawn in `font` with `authoredPx` of character spacing.
 * PowerPoint scales the authored character spacing of a small piece with its size too (COM
 * `BoundWidth`: 20 pt Arial small caps with `spc="500"` adds 4 pt after a lowercase letter and
 * 5 pt after a capital or a space), and does not reduce a superscript or subscript run.
 */
export function smallCapsTextPieces(
	text: string,
	font: RunFontSpec,
	authoredPx: number,
	baseline: number | undefined,
): SmallCapsTextPiece[] {
	const scale = powerPointSmallCapsScale(baseline);
	const size = font.fontSizePx;
	return powerPointSmallCapsRuns(text, size ?? 0).map((run): SmallCapsTextPiece => {
		const source = text.slice(run.from, run.to);
		const style: RunStyle = {};
		let pieceFont = font;
		let pieceAuthoredPx = authoredPx;
		if (run.small) {
			pieceAuthoredPx = authoredPx * scale;
			pieceFont = {
				...font,
				fontSizePx: size === undefined ? undefined : size * scale,
				caps: run.text !== source,
			};
			style.fontSize = `${scale}em`;
			if (pieceFont.caps) {
				style.textTransform = 'uppercase';
			}
		}
		const spacing = pieceLetterSpacing(pieceAuthoredPx, resolveMetricTrackingPx(source, pieceFont));
		style.letterSpacing = spacing ?? 'normal';
		Object.assign(style, trackingPendingStyle(pieceFont, pieceAuthoredPx));
		const piece: SmallCapsTextPiece = {
			text: source,
			from: run.from,
			to: run.to,
			font: pieceFont,
			authoredPx: pieceAuthoredPx,
			style,
		};
		if (run.small) {
			piece.smallCapsScale = scale;
		}
		return piece;
	});
}

/** One piece of a run, ready for the per-word metric split. */
export type CapsRunPiece = SmallCapsTextPiece;

/**
 * The pieces of a run as sibling runs: the run whole unless it is small caps, else its lowercase
 * pieces as capitals at PowerPoint's size (in px, or `em` when the size is unknown) and the rest at
 * full size, each with the run's `style` and its own size, case and letter-spacing.
 */
export function splitSmallCapsRun(
	text: string,
	style: RunStyle,
	font: RunFontSpec,
	segmentStyle: TextSegment['style'],
): CapsRunPiece[] {
	const authoredPx = authoredLetterSpacingPx(segmentStyle);
	if (segmentStyle?.textCaps !== 'small') {
		return [{ text, from: 0, to: text.length, style, font, authoredPx }];
	}
	const base: RunStyle = { ...style };
	delete base.fontVariantCaps;
	return smallCapsTextPieces(text, font, authoredPx, segmentStyle.baseline).map((piece) => {
		const pieceStyle: RunStyle = { ...base, ...piece.style };
		if (piece.style.letterSpacing === 'normal') {
			delete pieceStyle.letterSpacing;
		}
		if (piece.smallCapsScale !== undefined && piece.font.fontSizePx !== undefined) {
			pieceStyle.fontSize = `${piece.font.fontSizePx}px`;
		}
		return { ...piece, style: pieceStyle };
	});
}
