import type { LineBoxFn } from './paragraph-layout';
import type { LayoutFloatBox, LayoutPageBox } from './result';

/** Word's default distance between wrapped text and a picture's sides (`distL`/`distR`, 1/8 in). */
const SIDE_DISTANCE_PX = 12;
/** Narrower than this, a side is left empty and the line moves below the picture. */
const MIN_SIDE_WIDTH_PX = 48;

/** Where text may not go on a page, in page coordinates (CSS pixels). */
export interface Exclusion {
	xPx: number;
	yPx: number;
	widthPx: number;
	heightPx: number;
	/** Top-and-bottom wrapping keeps both sides empty. */
	topAndBottom: boolean;
	/** `wrapText="bothSides"`: text fills both sides of the picture on the same line. */
	bothSides?: boolean;
	/** Minimum side space (px) required to place lines beside this exclusion; defaults to 48 px (36 pt). */
	minSideWidthPx?: number;
	/** True when this exclusion comes from a floating table (`w:tblpPr`). */
	fromTable?: true;
}

/** Whether text wraps around a floating object (any wrapping but none, in front or behind). */
export function wrapsText(float: Pick<LayoutFloatBox, 'wrap'>): boolean {
	return Boolean(float.wrap && float.wrap !== 'none');
}

/** The area a wrapped floating object takes from the text, with Word's default side distance. */
export function floatExclusion(
	float: Pick<
		LayoutFloatBox,
		| 'xPx'
		| 'yPx'
		| 'widthPx'
		| 'heightPx'
		| 'wrap'
		| 'wrapText'
		| 'wrapSidesPx'
		| 'wrapTopPx'
		| 'wrapBottomPx'
	>,
): Exclusion {
	const left = float.wrapSidesPx?.left ?? SIDE_DISTANCE_PX;
	const right = float.wrapSidesPx?.right ?? SIDE_DISTANCE_PX;
	const top = float.wrapTopPx ?? 0;
	const bottom = float.wrapBottomPx ?? 0;
	return {
		xPx: float.xPx - left,
		yPx: float.yPx - top,
		widthPx: float.widthPx + left + right,
		heightPx: float.heightPx + top + bottom,
		topAndBottom: float.wrap === 'topAndBottom',
		...(float.wrapText === 'bothSides' ? { bothSides: true } : {}),
	};
}

export function floatExclusions(floats: readonly LayoutFloatBox[]): Exclusion[] {
	return floats.filter((float) => wrapsText(float) && !float.inCell).map(floatExclusion);
}

/**
 * Areas that wrapped floating pictures and floating tables take from the text, per page index.
 * An object laid out in a table cell wraps only that cell's text (`cell-floats.ts`).
 */
export function wrapExclusions(
	pages: LayoutPageBox[],
	flowedWraps?: WeakSet<LayoutFloatBox>,
): Map<number, Exclusion[]> {
	const exclusions = new Map<number, Exclusion[]>();
	for (const page of pages) {
		const floats = page.floats ?? [];
		const list = floatExclusions(
			flowedWraps ? floats.filter((float) => !flowedWraps.has(float)) : floats,
		);
		// Floating tables (`w:tblpPr`) and text frames (`w:framePr`): text wraps around their boxes.
		for (const column of page.columns)
			for (const block of column.blocks) {
				if (block.kind === 'paragraph' && block.floating) {
					const frame = block.floating;
					if (frame.wrap === 'none' || frame.frameHeightPx === undefined) continue;
					list.push({
						xPx: page.marginLeftPx + column.xPx + (block.xPx ?? 0) - frame.hSpacePx,
						yPx: page.marginTopPx + block.yPx - frame.vSpacePx,
						widthPx: (block.widthPx ?? 0) + frame.hSpacePx * 2,
						heightPx: frame.frameHeightPx + frame.vSpacePx * 2,
						topAndBottom: frame.wrap === 'notBeside',
						...(frame.wrap === 'around' ? { bothSides: true } : {}),
					});
					continue;
				}
				if (block.kind !== 'table' || !block.floating) continue;
				const distance = block.floating;
				list.push({
					xPx: page.marginLeftPx + column.xPx + (block.xPx ?? 0) - distance.leftPx,
					yPx: page.marginTopPx + block.yPx - distance.topPx,
					widthPx: (block.widthPx ?? 0) + distance.leftPx + distance.rightPx,
					heightPx: block.heightPx + distance.topPx + distance.bottomPx,
					topAndBottom: false,
					bothSides: true,
					// Word fills side space beside a floating table once it is wider than 18 pt (24 px) (#594).
					minSideWidthPx: 24,
					fromTable: true,
				});
			}
		if (list.length) exclusions.set(page.index, list);
	}
	return exclusions;
}

function sameExclusionList(
	a: readonly Exclusion[] | undefined,
	b: readonly Exclusion[] | undefined,
): boolean {
	const aLen = a?.length ?? 0;
	const bLen = b?.length ?? 0;
	if (aLen !== bLen) return false;
	for (let i = 0; i < aLen; i++) {
		const x = a![i]!;
		const y = b![i]!;
		if (
			Math.round(x.xPx) !== Math.round(y.xPx) ||
			Math.round(x.yPx) !== Math.round(y.yPx) ||
			Math.round(x.widthPx) !== Math.round(y.widthPx) ||
			Math.round(x.heightPx) !== Math.round(y.heightPx) ||
			x.topAndBottom !== y.topAndBottom ||
			Boolean(x.bothSides) !== Boolean(y.bothSides)
		)
			return false;
	}
	return true;
}

/** Whether two exclusion maps place the same areas (to stop re-laying out once floats settle). */
export function sameExclusions(a: Map<number, Exclusion[]>, b: Map<number, Exclusion[]>): boolean {
	if (a.size !== b.size) return false;
	for (const [page, list] of a) {
		if (!sameExclusionList(list, b.get(page))) return false;
	}
	return true;
}

/**
 * Both pages' exclusions, for a layout that would otherwise alternate between two states: a wrapped
 * object near the foot of a page pushes its anchor paragraph to the next page, where the object no
 * longer takes room on the first page, so the next pass brings the paragraph back (#699).
 */
export function unionExclusions(
	a: Map<number, Exclusion[]>,
	b: Map<number, Exclusion[]>,
): Map<number, Exclusion[]> {
	const union = new Map(a);
	for (const [page, list] of b) {
		const own = union.get(page) ?? [];
		const added = list.filter((item) => !own.some((other) => sameExclusionList([item], [other])));
		union.set(page, [...own, ...added]);
	}
	return union;
}

/** Earliest page index whose exclusion list differs between `a` and `b`, or `Infinity` if equal. */
export function firstChangedExclusionPage(
	a: Map<number, Exclusion[]>,
	b: Map<number, Exclusion[]>,
): number {
	let earliest = Infinity;
	for (const [page, list] of a) {
		if (page < earliest && !sameExclusionList(list, b.get(page))) earliest = page;
	}
	for (const [page, list] of b) {
		if (page < earliest && !sameExclusionList(a.get(page), list)) earliest = page;
	}
	return earliest;
}

/**
 * Line boxes for a paragraph whose first line starts at `topPx` (page coordinates) in a column
 * spanning `columnLeftPx`..`columnLeftPx + columnWidthPx`: lines beside a picture use the wider
 * side of it (Word's "largest side"), and lines that cannot fit beside it move below it.
 */
export function lineBoxesFor(
	exclusions: readonly Exclusion[],
	topPx: number,
	columnLeftPx: number,
	columnWidthPx: number,
	track?: { topPx: number; bottomPx: number },
): LineBoxFn {
	return (yPx, heightPx) => {
		const top = topPx + yPx;
		let leftInsetPx = 0;
		let rightInsetPx = 0;
		let gapBeforePx = 0;
		let closestBottomPx = Infinity;
		let minimumSidePx = 0;
		let overlappingTables = 0;
		let pageSpanningWrap = false;
		const shared: { start: number; end: number }[] = [];
		for (const exclusion of exclusions) {
			const overlapsLine =
				exclusion.yPx < top + heightPx && exclusion.yPx + exclusion.heightPx > top;
			const start = exclusion.xPx - columnLeftPx;
			const end = start + exclusion.widthPx;
			if (!overlapsLine || end <= 0 || start >= columnWidthPx) continue;
			if (
				track &&
				exclusion.yPx <= track.topPx &&
				exclusion.yPx + exclusion.heightPx >= track.bottomPx
			)
				pageSpanningWrap = true;
			const left = Math.max(0, start);
			const right = Math.max(0, columnWidthPx - end);
			const minSide = exclusion.minSideWidthPx ?? MIN_SIDE_WIDTH_PX;
			closestBottomPx = Math.min(closestBottomPx, exclusion.yPx + exclusion.heightPx);
			minimumSidePx = Math.max(minimumSidePx, minSide);
			if (exclusion.fromTable) overlappingTables++;
			const tooNarrow =
				exclusion.minSideWidthPx !== undefined
					? Math.max(left, right) <= minSide + 1e-6
					: Math.max(left, right) < minSide;
			if (exclusion.topAndBottom || tooNarrow) {
				gapBeforePx = Math.max(gapBeforePx, exclusion.yPx + exclusion.heightPx - top);
				continue;
			}
			const bothFit =
				exclusion.minSideWidthPx !== undefined
					? Math.min(left, right) > minSide + 1e-6
					: Math.min(left, right) >= minSide;
			if (exclusion.bothSides && bothFit) {
				shared.push({ start, end });
				continue;
			}
			if (left >= right) rightInsetPx = Math.max(rightInsetPx, columnWidthPx - start);
			else leftInsetPx = Math.max(leftInsetPx, end);
		}
		// One picture with room on both sides lets a line continue past it; with several pictures or
		// an inset already taken, fall back to the larger side of each.
		const single = shared.length === 1 && !leftInsetPx && !rightInsetPx ? shared[0] : undefined;
		if (!single)
			for (const { start, end } of shared) {
				if (start >= columnWidthPx - end)
					rightInsetPx = Math.max(rightInsetPx, columnWidthPx - start);
				else leftInsetPx = Math.max(leftInsetPx, end);
			}
		// Adjacent floating tables can leave a shared gap too narrow for text. Retry at the next
		// lower edge so the shorter table can clear before the taller one.
		if (
			overlappingTables > 1 &&
			!gapBeforePx &&
			leftInsetPx &&
			rightInsetPx &&
			columnWidthPx - leftInsetPx - rightInsetPx < minimumSidePx
		)
			gapBeforePx = closestBottomPx - top;
		return {
			leftInsetPx,
			rightInsetPx,
			gapBeforePx,
			...(pageSpanningWrap ? { pageSpanningWrap: true } : {}),
			...(single ? { hole: { startPx: single.start, endPx: single.end } } : {}),
		};
	};
}
