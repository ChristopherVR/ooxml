import type { VerticalMetrics } from '../../../text/font-metrics/vertical-metrics';

/** PowerPoint's single line pitch as a multiple of the font size. */
export const POWERPOINT_SINGLE_LINE_PITCH = 1.2;
/** Where PowerPoint puts the baseline in a line that is not at or under single spacing. */
export const POWERPOINT_BASELINE_SHARE = 0.75;
/** A pitch this close to single spacing counts as single. */
export const POWERPOINT_SINGLE_PITCH_EPSILON = 0.001;

/** Baseline in pixels from the top of a line. With unknown descent, use the 75% floor. */
export function powerPointBaseline(pitch: number, size: number, descent?: number): number {
	const share = POWERPOINT_BASELINE_SHARE * pitch;
	const single = size * POWERPOINT_SINGLE_LINE_PITCH;
	if (descent === undefined || pitch > single * (1 + POWERPOINT_SINGLE_PITCH_EPSILON)) {
		return share;
	}
	// Exactly single spacing keeps the font's own descent below the baseline,
	// however deep (Segoe Script's 0.375 em would otherwise be lifted to 75%);
	// the 75% floor only holds the tighter spacings.
	return pitch >= single * (1 - POWERPOINT_SINGLE_PITCH_EPSILON)
		? pitch - descent
		: Math.max(share, pitch - descent);
}

/**
 * The descent (px) PowerPoint keeps below the baseline of a single line of
 * `size` px text: the font's ascent and descent scaled to fill its 1.2 pitch.
 * `box` is the font's ascent and descent at any one size.
 */
export function powerPointDescent(size: number, box: VerticalMetrics): number {
	const total = box.ascent + box.descent + (box.lineGap ?? 0);
	return total > 0 ? (POWERPOINT_SINGLE_LINE_PITCH * size * box.descent) / total : box.descent;
}
