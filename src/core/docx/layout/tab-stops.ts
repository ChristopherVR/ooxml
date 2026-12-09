import type { LayoutRun, LayoutTabStop } from './input';
import { DEFAULT_TAB_STOP_PX } from './units';

export interface TabPlacement {
	widthPx: number;
	/**
	 * Where the text after a right, centre or decimal tab ends, from the line's text margin: known
	 * from the stop itself, so a segment that ends exactly at the margin needs no sum of widths.
	 * Absent when the text is too wide for the room the stop leaves.
	 */
	endPx?: number;
	leader?: LayoutTabStop['leader'];
	/** The text after the tab fills the line from it, its end flush with the line's right limit. */
	flush?: true;
	/** An aligned custom stop whose width a legacy line may omit when aligning. */
	forgetAlignment?: true;
	/** A right stop in the right indent: where the text after it may end (see `placeTab`). */
	reachPx?: number;
}

/**
 * Where a tab at `positionPx` (from the paragraph's text margin) advances to, as Word does:
 * the next stop after it, a custom one or the hanging indent (an implicit stop that comes before
 * any custom stop past it), else the next default stop. `followingPx` is the width of the text after the tab up to the
 * next tab or line end, used by right, center and decimal stops; `beforeDecimalPx` is the part
 * of it before the first decimal separator. A right stop past `rightEdgePx` (the line's right
 * limit) acts as if it were at that edge: Word ends the text there rather than wrapping it.
 * `reachEdgePx` (the right margin, when the right indent stops short of it) lets a right stop
 * in the right indent keep its place, as Word's table of contents styles rely on (a right
 * indent of 360 twips, page numbers on a stop at the margin; M-106): `reachPx` then tells the
 * caller how far the text after the tab may run.
 */
export function placeTab(
	positionPx: number,
	stops: readonly LayoutTabStop[],
	hangingStopPx: number | undefined,
	followingPx: number,
	beforeDecimalPx: number,
	defaultStopPx = DEFAULT_TAB_STOP_PX,
	rightEdgePx = Infinity,
	options?: { listSuffix?: boolean; forgetLastAlignment?: true },
	reachEdgePx = rightEdgePx,
): TabPlacement {
	const { custom, hangingFirst } = nextStop(positionPx, stops, hangingStopPx, options?.listSuffix);
	if (custom && !hangingFirst) {
		const rightAligned = custom.align === 'right' || custom.align === 'end';
		const edgePx = Math.max(rightEdgePx, reachEdgePx);
		const stopPx =
			rightAligned && custom.posPx > edgePx && positionPx < edgePx ? edgePx : custom.posPx;
		let shift = rightAligned ? followingPx : 0;
		let end = stopPx;
		if (custom.align === 'center') end += shift = followingPx / 2;
		else if (custom.align === 'decimal') end += followingPx - (shift = beforeDecimalPx);
		// Centre or decimal text that would end past the line's right limit is moved left to end
		// at it, as Word does, when it still clears the text before the tab. Text that cannot fit
		// even moved fills the line from the tab word by word, moving left as it grows (#442).
		// A right stop in the right indent lets its text run to the stop.
		const limitPx = rightAligned ? edgePx : rightEdgePx;
		if (shift > 0 && end > limitPx && positionPx + followingPx > limitPx)
			return { widthPx: 0, flush: true };
		const lead = shift > 0 && end > limitPx ? end - limitPx : 0;
		const distance = stopPx - lead - positionPx;
		return {
			widthPx: Math.max(0, distance - shift),
			...(shift > 0 && distance >= shift ? { endPx: end - lead } : {}),
			...(options?.forgetLastAlignment && shift > 0 ? { forgetAlignment: true } : {}),
			...(custom.leader && custom.leader !== 'none' ? { leader: custom.leader } : {}),
			...(rightAligned && stopPx > rightEdgePx && stopPx <= edgePx ? { reachPx: stopPx } : {}),
		};
	}
	if (hangingFirst && hangingStopPx !== undefined)
		return { widthPx: Math.max(0, hangingStopPx - positionPx) };
	if (defaultStopPx <= 0) return { widthPx: 0 };
	// Guard against IEEE-754 rounding when positionPx lands on a multiple of defaultStopPx (#606).
	const next = (Math.floor((positionPx + 1e-6) / defaultStopPx) + 1) * defaultStopPx;
	return { widthPx: next - positionPx };
}

/**
 * The custom stop a tab at `positionPx` goes to, and whether the hanging indent (an implicit stop
 * that comes before any custom stop past it, #422) takes the tab first.
 */
function nextStop(
	positionPx: number,
	stops: readonly LayoutTabStop[],
	hangingStopPx: number | undefined,
	listSuffix = false,
): { custom: LayoutTabStop | undefined; hangingFirst: boolean } {
	const reaches = (stop: number) =>
		listSuffix ? stop >= positionPx - 1e-6 : stop > positionPx + 0.5;
	const custom = stops
		.filter((stop) => stop.align !== 'clear' && stop.align !== 'bar')
		.sort((a, b) => a.posPx - b.posPx)
		.find((stop) => reaches(stop.posPx));
	// A custom stop even a twip past the hanging indent leaves the tab to the indent; one at the
	// indent itself takes it, with its alignment.
	const hangingFirst =
		hangingStopPx !== undefined &&
		reaches(hangingStopPx) &&
		(!custom || hangingStopPx < custom.posPx - 1e-6);
	return { custom, hangingFirst };
}

/** Whether a tab at `positionPx` goes to a custom stop, of any alignment, rather than a default one. */
export function goesToCustomStop(
	positionPx: number,
	stops: readonly LayoutTabStop[],
	hangingStopPx: number | undefined,
): boolean {
	const { custom, hangingFirst } = nextStop(positionPx, stops, hangingStopPx);
	return custom !== undefined && !hangingFirst;
}

/**
 * Where a positional tab (`w:ptab`) at `positionPx` advances to, whatever the tab stops: its
 * alignment point between `startPx` and `endPx` (the text margins or the paragraph's indents),
 * with the text after it (`followingPx` wide) starting, centred or ending there. Undefined when
 * the line is already past that point, so the tab goes to it on the next line.
 */
export function placePositionalTab(
	positionPx: number,
	tab: NonNullable<LayoutRun['positionalTab']>,
	startPx: number,
	endPx: number,
	followingPx: number,
): TabPlacement | undefined {
	const target =
		tab.alignment === 'left' ? startPx : tab.alignment === 'center' ? (startPx + endPx) / 2 : endPx;
	if (positionPx > target + 0.5) return undefined;
	const shift =
		tab.alignment === 'right' ? followingPx : tab.alignment === 'center' ? followingPx / 2 : 0;
	return {
		widthPx: Math.max(0, target - shift - positionPx),
		...(tab.alignment !== 'left' && target - shift >= positionPx
			? { endPx: tab.alignment === 'center' ? target + followingPx / 2 : target }
			: {}),
		...(tab.leader && tab.leader !== 'none' ? { leader: tab.leader } : {}),
	};
}
