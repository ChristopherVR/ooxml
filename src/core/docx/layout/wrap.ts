import type { LineBoxFn, LineStartWord } from './paragraph-layout';
import type { LayoutFloatBox, LayoutPageBox } from './result';
import type { Point } from '../../geometry/element-transform';
import { turnedPoints } from '../wrap-outline';
import { quarterTurned, roomOf } from './turned-frame';

/** Word's default distance between wrapped text and a picture's sides (`distL`/`distR`, 1/8 in). */
const SIDE_DISTANCE_PX = 12;
/**
 * Narrower than 18 pt, a side or a strip between two pictures is left empty and the line moves
 * below (Word 16, `__fixtures__/narrow-wrap-sides`: 17 and 18 pt, whatever the size of the text or
 * the paragraph mark).
 */
export const MIN_SIDE_WIDTH_PX = 24;
/** Word fills a side beside a floating table once it is wider than 18 pt (#594). */
export const FLOATING_TABLE_MIN_SIDE_WIDTH_PX = 24;

/** Where text may not go on a page, in page coordinates (CSS pixels). */
export interface Exclusion {
	xPx: number;
	yPx: number;
	widthPx: number;
	heightPx: number;
	/** Top-and-bottom wrapping keeps both sides empty. */
	topAndBottom: boolean;
	bottomClamped?: true;
	/** Body paragraph that owns the drawing anchor, when known. */
	anchorParagraphId?: string;
	/** Drawing ordinal within its anchor paragraph; only available after placing body floats. */
	anchorFloatIndex?: number;
	/** `wrapText="bothSides"`: text fills both sides of the picture on the same line. */
	bothSides?: boolean;
	/** Only this side of the picture may contain text, even when it is narrower. */
	textSide?: 'left' | 'right';
	/** Minimum side space (px) required to place lines beside this exclusion; defaults to 24 px (18 pt). */
	minSideWidthPx?: number;
	/** True when this exclusion comes from a floating table (`w:tblpPr`). */
	fromTable?: true;
	/**
	 * A picture placed from the top of the paragraph it is anchored to, before that paragraph's
	 * space before (in a table cell): a first line pushed below it keeps that space above it.
	 */
	keepsSpaceBefore?: true;
	/** The floating table's block id, to tell a table placed again in this pass from its last place. */
	tableId?: string;
	/** A paragraph's last line fits above this table only with its spacing after (before mode 15). */
	spaceAfterAbove?: true;
	/** True when this exclusion comes from a legacy paragraph frame (`w:framePr`). */
	fromTextFrame?: true;
	/** An inline-flow mark may need to clear adjacent wrapped text boxes in whole lines. */
	textBox?: true;
	textBoxWrapPadding?: { top: number; bottom: number };
	/** The transformed wrap contour, with padding applied to the line's occupied interval. */
	contour?: { vertices: Point[]; left: number; right: number };
	/**
	 * The body paragraph a picture is anchored to, when the picture sits at or below that
	 * paragraph's top: it cannot reach text laid out before its anchor in a consistent layout.
	 */
	anchorBlockId?: string;
	/** Top of that paragraph's frame (`originYPx`) when the picture was placed. */
	anchorOriginPx?: number;
	/** A picture placed from its paragraph that rises above that paragraph's top. */
	raised?: true;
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
		| 'wrapVerticalPx'
		| 'wrapPolygon'
	> &
		Partial<Pick<LayoutFloatBox, 'chart' | 'transform' | 'onSide'>> & { turned?: true },
	anchorParagraphId?: string,
	{ vertical = true }: { vertical?: boolean } = {},
): Exclusion {
	const contoured = float.wrap === 'tight' || float.wrap === 'through';
	const authored = contoured ? float.wrapPolygon : undefined;
	const left = authored?.leftPx ?? float.wrapSidesPx?.left ?? SIDE_DISTANCE_PX;
	const right = authored?.rightPx ?? float.wrapSidesPx?.right ?? SIDE_DISTANCE_PX;
	// The polygon turns with its shape; without one, Word wraps around the turned outline.
	const turn = authored
		? authored.rotation
		: contoured && ((float.chart?.rotation ?? float.transform?.rotation ?? 0) % 360 || undefined);
	const points = authored?.vertices ?? (turn ? CORNERS : undefined);
	// A contour is drawn from the frame before the turn, and other wrapping goes around the turned one.
	const frame = !contoured ? roomOf(float) : float.turned ? quarterTurned(float) : float;
	const vertices = points && turnedPoints(frame, points, turn || 0);
	// Text also keeps `distT`/`distB` (plus the effect extent) clear above and below the object, in
	// the body as in a footer (3316: a top-and-bottom logo's 36 pt distB puts the title 36 pt lower).
	// `vertical: false` leaves it to the caller (text boxes in the body, the legacy shared anchor).
	const spacing = vertical ? float.wrapVerticalPx : undefined;
	let top = frame.yPx - (spacing?.top ?? 0);
	let bottom = frame.yPx + frame.heightPx + (spacing?.bottom ?? 0);
	for (const point of vertices ?? []) {
		top = Math.min(top, point.y);
		bottom = Math.max(bottom, point.y);
	}
	return {
		xPx: frame.xPx - left,
		yPx: top,
		widthPx: frame.widthPx + left + right,
		heightPx: bottom - top,
		topAndBottom: float.wrap === 'topAndBottom',
		...(anchorParagraphId !== undefined && { anchorParagraphId }),
		...(float.wrapText === 'bothSides' ? { bothSides: true } : {}),
		...(float.wrapText === 'left' || float.wrapText === 'right'
			? { textSide: float.wrapText }
			: {}),
		...(vertices && { contour: { vertices, left, right } }),
	};
}

const CORNERS: readonly Point[] = [
	{ x: 0, y: 0 },
	{ x: 1, y: 0 },
	{ x: 1, y: 1 },
	{ x: 0, y: 1 },
];

/** Project a polygon's edges within the line's vertical band onto the horizontal axis. */
function contourRange(contour: NonNullable<Exclusion['contour']>, top: number, bottom: number) {
	let min = Infinity;
	let max = -Infinity;
	const include = (x: number) => {
		min = Math.min(min, x);
		max = Math.max(max, x);
	};
	const { vertices } = contour;
	let a = vertices.at(-1)!;
	for (const b of vertices) {
		// A contour that ends at the band's top leaves the line free: a line can start right at a
		// contour's bottom (R-polygone-pas).
		if (b.y > top && b.y <= bottom) include(b.x);
		const low = Math.min(a.y, b.y);
		const high = Math.max(a.y, b.y);
		// One that starts there takes its whole width at once: a triangle on its point, whose upper
		// side is at the line's top (Word 16).
		for (const edge of [top, bottom])
			if (edge >= low && edge < high && (edge > low || edge === top))
				include(a.x + ((b.x - a.x) * (edge - a.y)) / (b.y - a.y));
		a = b;
	}
	return min <= max ? { start: min - contour.left, end: max + contour.right } : undefined;
}

/** Word's tallest page, 22 inches. */
const TALLEST_PAGE_PX = 2112;

/**
 * How far a line blocked by a wrap contour moves down. Word 16 retries it a step lower each time,
 * a step being the single line height of its text, until the contour leaves it room:
 * the line lands on the first step at or below the contour's bottom, which can be past the
 * picture's box (R-polygone-pas: unedited tight polygons ending at 2000 to 21438 of 21600, at
 * 11 and 22 pt). A square wrap moves it straight to the bottom of the box instead.
 */
function contourStepGap(
	contour: NonNullable<Exclusion['contour']>,
	top: number,
	heightPx: number,
	stepPx: number,
	blocks: (band: { start: number; end: number }) => boolean,
): number {
	const bottom = contour.vertices.reduce((lowest, { y }) => Math.max(lowest, y), -Infinity);
	let gap = stepPx;
	// A line moved by more than a page is not on it: a file can put a point at any distance.
	while (top + gap < bottom - 1e-6 && gap < TALLEST_PAGE_PX) {
		const band = contourRange(contour, top + gap, top + gap + heightPx);
		if (!band || !blocks(band)) break;
		gap += stepPx;
	}
	return gap;
}

function sameContour(a: Exclusion['contour'], b: Exclusion['contour']): boolean {
	if (!a || !b) return a === b;
	return (
		a.left === b.left &&
		a.right === b.right &&
		a.vertices.length === b.vertices.length &&
		a.vertices.every((p, i) => {
			const q = b.vertices[i];
			return q && Math.round(p.x) === Math.round(q.x) && Math.round(p.y) === Math.round(q.y);
		})
	);
}

/** A picture positioned from its paragraph that starts at or below that paragraph's top. */
export function belowOwnAnchorTop(float: LayoutFloatBox): boolean {
	const rel = float.relativeFromV;
	return (rel === undefined || rel === 'paragraph') && roomOf(float).yPx >= float.originYPx - 1e-6;
}

/** A picture positioned from its paragraph that starts above that paragraph's top. */
function risesAboveOwnAnchor(float: LayoutFloatBox): boolean {
	const rel = float.relativeFromV;
	return (rel === undefined || rel === 'paragraph') && roomOf(float).yPx < float.originYPx - 1e-6;
}

export function floatExclusions(floats: readonly LayoutFloatBox[]): Exclusion[] {
	return floats
		.filter((float) => wrapsText(float) && !float.inCell)
		.map((float) => floatExclusion(float, float.blockId));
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
		// Track drawing identity only for body pagination; story wrap uses geometry alone.
		const list: Exclusion[] = (page.floats ?? [])
			.filter((float) => wrapsText(float) && !float.inCell && !flowedWraps?.has(float))
			.map((float) => {
				const textBox =
					float.textBox &&
					(float.wrap === 'square' || float.wrap === 'tight' || float.wrap === 'through');
				// A wrapped text box keeps its distT/distB only from empty paragraph marks
				// (`textBoxWrapPadding`, section-flow.ts); Word sets text lines against its box.
				const exclusion = floatExclusion(float, float.blockId, { vertical: !textBox });
				return {
					...exclusion,
					anchorFloatIndex: float.index,
					...(exclusion.topAndBottom ? {} : { keepsSpaceBefore: true as const }),
					...(belowOwnAnchorTop(float)
						? { anchorBlockId: float.blockId, anchorOriginPx: float.originYPx }
						: risesAboveOwnAnchor(float)
							? { raised: true as const }
							: {}),
					...(float.bottomClamped &&
						float.yPx + float.heightPx <= page.heightPx + 1e-6 && { bottomClamped: true }),
					...(textBox && { textBox: true }),
					...(textBox &&
						!exclusion.contour &&
						float.wrapVerticalPx && {
							textBoxWrapPadding: float.wrapVerticalPx,
						}),
				};
			});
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
						fromTextFrame: true,
						...(frame.wrapSideWidthPx !== undefined
							? { minSideWidthPx: frame.wrapSideWidthPx }
							: {}),
						...(frame.wrap === 'around' ? { bothSides: true } : {}),
					});
					continue;
				}
				const table = floatingTableExclusion(page, column, block);
				if (table) list.push(table);
			}
		if (list.length) exclusions.set(page.index, list);
	}
	return exclusions;
}

/** The area a floating table (`w:tblpPr`) laid out on `page` takes from the text, if `block` is one. */
export function floatingTableExclusion(
	page: LayoutPageBox,
	column: LayoutPageBox['columns'][number],
	block: LayoutPageBox['columns'][number]['blocks'][number],
): Exclusion | undefined {
	if (block.kind !== 'table' || !block.floating) return undefined;
	const distance = block.floating;
	return {
		xPx: page.marginLeftPx + column.xPx + (block.xPx ?? 0) - distance.leftPx,
		yPx: page.marginTopPx + block.yPx - distance.topPx,
		widthPx: (block.widthPx ?? 0) + distance.leftPx + distance.rightPx,
		heightPx: block.heightPx + distance.topPx + distance.bottomPx,
		topAndBottom: false,
		bothSides: true,
		minSideWidthPx: FLOATING_TABLE_MIN_SIDE_WIDTH_PX,
		fromTable: true,
		tableId: block.blockId,
		...(distance.spaceAfterAbove && { spaceAfterAbove: true as const }),
	};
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
			x.bottomClamped !== y.bottomClamped ||
			x.minSideWidthPx !== y.minSideWidthPx ||
			x.fromTable !== y.fromTable ||
			x.tableId !== y.tableId ||
			x.fromTextFrame !== y.fromTextFrame ||
			x.anchorParagraphId !== y.anchorParagraphId ||
			x.textBox !== y.textBox ||
			x.textBoxWrapPadding?.top !== y.textBoxWrapPadding?.top ||
			x.textBoxWrapPadding?.bottom !== y.textBoxWrapPadding?.bottom ||
			!sameContour(x.contour, y.contour) ||
			x.textSide !== y.textSide ||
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

/** Bound extra passes for chains of wrapped pictures moving between pages (#847). */
export const FLOAT_PAGE_RECONCILIATION_PASSES = 5;

function drawingPages(
	exclusionsByPage: ReadonlyMap<number, Exclusion[]>,
): Map<string, Map<number, number>> {
	const result = new Map<string, Map<number, number>>();
	for (const [page, exclusions] of exclusionsByPage)
		for (const { anchorParagraphId, anchorFloatIndex } of exclusions) {
			if (anchorParagraphId === undefined || anchorFloatIndex === undefined) continue;
			let drawings = result.get(anchorParagraphId);
			if (!drawings) result.set(anchorParagraphId, (drawings = new Map()));
			drawings.set(anchorFloatIndex, page);
		}
	return result;
}

/** Accept a cycle-breaking union only if everything outside the moving drawings still fits. */
export function verifyResolvedFloatCycle(
	before: Map<number, Exclusion[]>,
	after: Map<number, Exclusion[]>,
): ((candidate: Map<number, Exclusion[]>) => boolean) | undefined {
	const previousPages = drawingPages(before);
	const nextPages = drawingPages(after);
	const moving = new Map<string, Set<number>>();
	for (const [id, drawings] of previousPages)
		for (const [index, page] of drawings) {
			const next = nextPages.get(id)?.get(index);
			if (next === undefined || next === page) continue;
			let indices = moving.get(id);
			if (!indices) moving.set(id, (indices = new Set()));
			indices.add(index);
		}
	if (!moving.size) return undefined;
	const fixedExclusions = (exclusionsByPage: Map<number, Exclusion[]>) => {
		const result = new Map<number, Exclusion[]>();
		for (const [page, exclusions] of exclusionsByPage) {
			const fixed = exclusions.filter(
				({ anchorParagraphId, anchorFloatIndex }) =>
					anchorParagraphId === undefined ||
					anchorFloatIndex === undefined ||
					!moving.get(anchorParagraphId)?.has(anchorFloatIndex),
			);
			if (fixed.length) result.set(page, fixed);
		}
		return result;
	};
	const fixed = fixedExclusions(after);
	if (!sameExclusions(fixed, fixedExclusions(before))) return undefined;
	return (candidate) => {
		if (!sameExclusions(fixed, fixedExclusions(candidate))) return false;
		const actualPages = drawingPages(candidate);
		for (const [id, indices] of moving)
			for (const index of indices) {
				const page = actualPages.get(id)?.get(index);
				if (
					page === undefined ||
					(page !== previousPages.get(id)?.get(index) && page !== nextPages.get(id)?.get(index))
				) {
					return false;
				}
			}
		return true;
	};
}

export function countFloatExclusionsMovedPage(
	before: ReadonlyMap<number, Exclusion[]>,
	after: ReadonlyMap<number, Exclusion[]>,
): number {
	const nextPages = drawingPages(after);
	let moved = 0;
	for (const [page, exclusions] of before)
		for (const { anchorParagraphId, anchorFloatIndex } of exclusions) {
			if (anchorParagraphId === undefined || anchorFloatIndex === undefined) continue;
			const next = nextPages.get(anchorParagraphId)?.get(anchorFloatIndex);
			if (next !== undefined && next !== page) moved++;
		}
	return moved;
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

// A blocked side contributes no room, even if it is the wider side of the object.
export function wrapSideWidths(
	side: string | undefined,
	start: number,
	end: number,
	columnWidthPx: number,
) {
	return {
		left: side === 'right' ? 0 : Math.max(0, start),
		right: side === 'left' ? 0 : Math.max(0, columnWidthPx - end),
	};
}

/**
 * Line boxes for a paragraph whose first line starts at `topPx` (page coordinates) in a column
 * spanning `columnLeftPx`..`columnLeftPx + columnWidthPx`. Use the wider side by default.
 * A line with no room on an allowed side moves down until it fits.
 */
export function lineBoxesFor(
	exclusions: readonly Exclusion[],
	topPx: number,
	columnLeftPx: number,
	columnWidthPx: number,
	track?: { topPx: number; bottomPx: number; emptyMarkHeightPx?: number },
	paragraphSpacing?: { id: string; beforePx: number },
): LineBoxFn {
	return (yPx, heightPx, firstLine, stepPx, word) => {
		const top = topPx + yPx;
		// A line that runs past the bottom margin is not placed on this page: it is laid out again
		// where it lands. Wrapping it around this page's objects would change how many lines the
		// rest of the paragraph takes, and widow control counts them.
		if (track && top + heightPx > track.bottomPx + 1e-6)
			return { leftInsetPx: 0, rightInsetPx: 0, gapBeforePx: 0 };
		let leftInsetPx = 0;
		let rightInsetPx = 0;
		let gapBeforePx = 0;
		let closestBottomPx = Infinity;
		let minimumStripPx = 0;
		let strictStrip = false;
		let restrictedSide = false;
		let overlappingTextBoxes = 0;
		let pageSpanningWrap = false;
		let ownBottomClampedWrap = false;
		let clearsLegacyFloatingTable = false;
		let besideWrappedDrawing = false;
		const shared: { start: number; end: number }[] = [];
		const beside: { start: number; end: number }[] = [];
		const besideExclusions: Exclusion[] = [];
		const line: PushedLine = {
			top,
			heightPx,
			stepPx,
			columnLeftPx,
			beforePx: yPx <= 1e-6 ? (paragraphSpacing?.beforePx ?? 0) : 0,
		};
		for (const exclusion of exclusions) {
			const overlapsLine =
				exclusion.yPx < top + heightPx && exclusion.yPx + exclusion.heightPx > top;
			if (!overlapsLine) continue;
			const interval = exclusion.contour && contourRange(exclusion.contour, top, top + heightPx);
			if (exclusion.contour && !interval) continue;
			const start = (interval?.start ?? exclusion.xPx) - columnLeftPx;
			const end = (interval?.end ?? exclusion.xPx + exclusion.widthPx) - columnLeftPx;
			if (end <= 0 || start >= columnWidthPx) continue;
			if (
				track &&
				exclusion.yPx <= track.topPx &&
				exclusion.yPx + exclusion.heightPx >= track.bottomPx
			)
				pageSpanningWrap = true;
			const { left, right } = wrapSideWidths(exclusion.textSide, start, end, columnWidthPx);
			if (exclusion.textSide) restrictedSide = true;
			const minSide = exclusion.minSideWidthPx ?? MIN_SIDE_WIDTH_PX;
			closestBottomPx = Math.min(closestBottomPx, exclusion.yPx + exclusion.heightPx);
			if (exclusion.textBox) overlappingTextBoxes++;
			const tooNarrow = exclusion.fromTable
				? Math.max(left, right) <= minSide + 1e-6
				: Math.max(left, right) + 1e-6 < minSide;
			if (exclusion.topAndBottom || tooNarrow) {
				// Word preserves the collapsed before-spacing below a preceding top-and-bottom
				// picture when it displaces the first line (#817). Don't apply it again for a
				// picture anchored in this paragraph, whether positioned now or on a prior pass.
				const preserveBefore =
					firstLine &&
					paragraphSpacing &&
					exclusion.topAndBottom &&
					exclusion.anchorParagraphId !== paragraphSpacing.id &&
					!exclusion.fromTextFrame &&
					!exclusion.fromTable;
				const gap =
					dropPast(exclusion, line, (from, to) => {
						const room = wrapSideWidths(exclusion.textSide, from, to, columnWidthPx);
						return Math.max(room.left, room.right) + 1e-6 < minSide;
					}) + (preserveBefore ? paragraphSpacing.beforePx : 0);
				if (gap > gapBeforePx) {
					gapBeforePx = gap;
					clearsLegacyFloatingTable =
						exclusion.fromTable === true && exclusion.spaceAfterAbove === true;
					ownBottomClampedWrap =
						!!exclusion.bottomClamped && exclusion.anchorParagraphId === paragraphSpacing?.id;
				}
				continue;
			}
			minimumStripPx = Math.max(minimumStripPx, minSide);
			if (exclusion.fromTable) strictStrip = true;
			if (!exclusion.fromTable && !exclusion.fromTextFrame) besideWrappedDrawing = true;
			beside.push({ start, end });
			besideExclusions.push(exclusion);
			const bothFit = exclusion.fromTable
				? Math.min(left, right) > minSide + 1e-6
				: Math.min(left, right) + 1e-6 >= minSide;
			if (exclusion.bothSides && bothFit) {
				shared.push({ start, end });
				continue;
			}
			if (left >= right) rightInsetPx = Math.max(rightInsetPx, columnWidthPx - start);
			else leftInsetPx = Math.max(leftInsetPx, end);
		}
		const stripFits = (widthPx: number) =>
			strictStrip ? widthPx > minimumStripPx + 1e-6 : widthPx + 1e-6 >= minimumStripPx;
		// Objects with room on both sides (pictures, floating tables and text frames) let a line
		// continue past them, filling each strip they leave that is wide enough.
		let holes: { startPx: number; endPx: number }[] | undefined;
		if (shared.length === 1 && !leftInsetPx && !rightInsetPx)
			holes = [{ startPx: shared[0]!.start, endPx: shared[0]!.end }];
		else if (shared.length) {
			const strips = freeSpans(shared, leftInsetPx, columnWidthPx - rightInsetPx).filter((strip) =>
				stripFits(strip.end - strip.start),
			);
			if (strips.length) {
				leftInsetPx = strips[0]!.start;
				rightInsetPx = columnWidthPx - strips.at(-1)!.end;
				holes = strips
					.slice(1)
					.map((strip, index) => ({ startPx: strips[index]!.end, endPx: strip.start }));
			}
		}
		if (!holes)
			for (const { start, end } of shared) {
				if (start >= columnWidthPx - end)
					rightInsetPx = Math.max(rightInsetPx, columnWidthPx - start);
				else leftInsetPx = Math.max(leftInsetPx, end);
			}
		const pitch = track?.emptyMarkHeightPx;
		// Adjacent wraps on opposite sides can leave too little space; retry at the nearer bottom
		// edge so the shorter object can clear before the taller one.
		if (
			(beside.length > 1 || restrictedSide) &&
			!(pitch && overlappingTextBoxes > 1) &&
			!gapBeforePx &&
			leftInsetPx &&
			rightInsetPx &&
			!stripFits(columnWidthPx - leftInsetPx - rightInsetPx)
		)
			gapBeforePx = closestBottomPx - top;
		// Word 16 retries an empty mark at the next whole line position below the nearer box
		// when boxes on opposite sides leave no usable strip (#809). A mark that fits in any
		// strip of the column, such as past the outer side of a row of boxes, stays on its line.
		if (
			pitch &&
			overlappingTextBoxes > 1 &&
			!gapBeforePx &&
			leftInsetPx &&
			rightInsetPx &&
			!stripFits(columnWidthPx - leftInsetPx - rightInsetPx) &&
			widestFreeSpanPx(beside, columnWidthPx) < minimumStripPx
		)
			gapBeforePx = Math.max(1, Math.ceil((closestBottomPx - top) / pitch - 1e-6)) * pitch;
		if (word && beside.length && !gapBeforePx) {
			const taken = (holes ?? []).map(({ startPx, endPx }) => ({ start: startPx, end: endPx }));
			const strips = freeSpans(taken, leftInsetPx, columnWidthPx - rightInsetPx);
			if (!wordFits(word, strips, columnWidthPx))
				gapBeforePx = wordDrop(word, besideExclusions, strips.length, line, columnWidthPx);
		}
		return {
			leftInsetPx,
			rightInsetPx,
			gapBeforePx,
			...(besideWrappedDrawing ? { besideWrappedDrawing: true } : {}),
			...(pageSpanningWrap ? { pageSpanningWrap: true } : {}),
			...(ownBottomClampedWrap ? { ownBottomClampedWrap: true } : {}),
			...(clearsLegacyFloatingTable ? { clearsLegacyFloatingTable: true } : {}),
			...(holes?.length ? { holes } : {}),
		};
	};
}

/** Whether one of the strips of a line holds the line's first word, beside the indents. */
function wordFits(
	{ widthPx, leftPx, rightPx }: LineStartWord,
	strips: readonly { start: number; end: number }[],
	columnWidthPx: number,
): boolean {
	return strips.some(
		({ start, end }) =>
			Math.min(end, columnWidthPx - rightPx) - Math.max(start, leftPx) + 1e-6 >= widthPx,
	);
}

/** A line that an object pushes down. */
interface PushedLine {
	top: number;
	heightPx: number;
	stepPx: number | undefined;
	columnLeftPx: number;
	/** The paragraph's space before, on its first line. */
	beforePx: number;
}

/**
 * How far down a line goes to pass an object that `blocks` it, given the object's sides at the
 * line. A paragraph's first line takes its space before along below an object that keeps it
 * (R-avant-sous-flottant, M-143: floating tables; R-cote-etroit: pictures in cells;
 * `__fixtures__/narrow-wrap-sides`: pictures in the body), and steps along a contour with it.
 */
function dropPast(
	exclusion: Exclusion,
	{ top, heightPx, stepPx, columnLeftPx, beforePx }: PushedLine,
	blocks: (from: number, to: number) => boolean,
	inSteps = false,
): number {
	const { contour } = exclusion;
	const kept = exclusion.fromTable || exclusion.keepsSpaceBefore ? beforePx : 0;
	if (contour && !exclusion.topAndBottom && stepPx)
		return contourStepGap(contour, top - kept, heightPx + kept, stepPx + kept, (band) =>
			blocks(band.start - columnLeftPx, band.end - columnLeftPx),
		);
	const down = exclusion.yPx + exclusion.heightPx - top + kept;
	if (!inSteps || !stepPx) return down;
	return Math.ceil(down / (stepPx + kept) - 1e-6) * (stepPx + kept);
}

/**
 * How far down Word 16 retries a line whose first word has no room beside the objects it meets
 * (`__fixtures__/narrow-wrap-sides`): past the nearest. Before mode 15 it breaks the word instead,
 * except beside a contour and where pictures leave several strips, past which it goes in steps.
 * 0 leaves the line where it is.
 */
function wordDrop(
	word: LineStartWord,
	beside: readonly Exclusion[],
	strips: number,
	line: PushedLine,
	columnWidthPx: number,
): number {
	const blocked =
		({ textSide }: Exclusion) =>
		(from: number, to: number) => {
			const room = wrapSideWidths(textSide, from, to, columnWidthPx);
			const sides = [
				{ start: 0, end: room.left },
				{ start: columnWidthPx - room.right, end: columnWidthPx },
			];
			return !wordFits(word, sides, columnWidthPx);
		};
	if (word.breaks && strips < 2 && !beside.every(({ contour }) => contour)) return 0;
	return Math.min(...beside.map((item) => dropPast(item, line, blocked(item), word.breaks)));
}

/** The strips from `from` to `to` that none of `occupied` covers, left to right. */
function freeSpans(
	occupied: readonly { start: number; end: number }[],
	from: number,
	to: number,
): { start: number; end: number }[] {
	const spans: { start: number; end: number }[] = [];
	let edge = from;
	for (const { start, end } of [...occupied].sort((a, b) => a.start - b.start)) {
		if (Math.min(start, to) > edge) spans.push({ start: edge, end: Math.min(start, to) });
		edge = Math.max(edge, end);
	}
	if (to > edge) spans.push({ start: edge, end: to });
	return spans;
}

/** The widest column strip, in pixels, that none of `occupied` (column coordinates) covers. */
const widestFreeSpanPx = (
	occupied: readonly { start: number; end: number }[],
	columnWidthPx: number,
): number =>
	Math.max(0, ...freeSpans(occupied, 0, columnWidthPx).map(({ start, end }) => end - start));
