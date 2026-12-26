// Pure pane geometry: where the frozen and scrolling quadrants sit, how a cell maps to view
// pixels and back (hit testing), and header sizes. View coordinates have (0,0) at the top-left of
// the grid element, headers included. Cell coordinates come from the core's GridMetrics. In a
// right-to-left sheet the headings and column A are at the right edge: distances are worked out from
// that leading edge as for any other sheet, and `side` turns them into view coordinates and back.
import {
	planeX,
	revealInSplit,
	type CellRange,
	type FreezePane,
	type GridMetrics,
} from '../../index';
import { freezeEdges } from '../../freeze';
import type { SplitPaneName } from '../../model';

export type Quadrant = 'corner' | 'top' | 'left' | 'main';
export const QUADRANTS: readonly Quadrant[] = ['main', 'top', 'left', 'corner'];

export interface Box {
	x: number;
	y: number;
	w: number;
	h: number;
}

export interface GeometryInput {
	metrics: GridMetrics;
	freeze: FreezePane | undefined;
	headerW: number;
	headerH: number;
	/** Size of the whole grid element (headers included). */
	width: number;
	height: number;
	scrollLeft: number;
	scrollTop: number;
	/**
	 * A split window instead of a frozen one: bar positions in pixels (0 for none) and the scroll of
	 * the left and top panes. `scrollLeft` and `scrollTop` then scroll the right and bottom panes
	 * and are absolute plane offsets.
	 */
	split?: { x: number; y: number; left: number; top: number } | undefined;
}

export type HitArea = 'cell' | 'col-header' | 'row-header' | 'corner' | 'outside';
export interface Hit {
	area: HitArea;
	row: number;
	col: number;
}

/** Less than any pixel, more than the rounding of the widest sheet's coordinates. */
const HAIR = 1e-4;

export class GridGeometry {
	readonly metrics: GridMetrics;
	/** The first row and column after the frozen ones; 0 when none are frozen. */
	readonly fRows: number;
	readonly fCols: number;
	/** Plane offset of the left and top edge of the frozen or split panes. */
	readonly fixedOx: number;
	readonly fixedOy: number;
	readonly frozenW: number;
	readonly frozenH: number;
	readonly headerW: number;
	readonly headerH: number;
	readonly width: number;
	readonly height: number;
	readonly scrollLeft: number;
	readonly scrollTop: number;
	/** The split window, when there is one (it replaces the frozen panes). */
	readonly split: { x: number; y: number; left: number; top: number } | undefined;

	constructor(input: GeometryInput) {
		this.metrics = input.metrics;
		this.split = input.split && (input.split.x > 0 || input.split.y > 0) ? input.split : undefined;
		const edges = freezeEdges(this.split ? undefined : input.freeze);
		this.fRows = edges.bottom;
		this.fCols = edges.right;
		this.fixedOx = this.split?.left ?? input.metrics.colLeft(edges.left);
		this.fixedOy = this.split?.top ?? input.metrics.rowTop(edges.top);
		this.frozenW = this.split
			? this.split.x
			: this.fCols > 0
				? input.metrics.colLeft(this.fCols) - this.fixedOx
				: 0;
		this.frozenH = this.split
			? this.split.y
			: this.fRows > 0
				? input.metrics.rowTop(this.fRows) - this.fixedOy
				: 0;
		this.headerW = input.headerW;
		this.headerH = input.headerH;
		this.width = input.width;
		this.height = input.height;
		this.scrollLeft = Math.max(0, input.scrollLeft);
		this.scrollTop = Math.max(0, input.scrollTop);
	}

	/** Width / height of the cell area (no headers). */
	get cellsW(): number {
		return Math.max(0, this.width - this.headerW);
	}
	get cellsH(): number {
		return Math.max(0, this.height - this.headerH);
	}

	/**
	 * The view x of something `w` wide that starts `x` from the edge the columns start at, or the
	 * distance to that edge of something at view x. Left-to-right sheets have both alike.
	 */
	side(x: number, w = 0): number {
		return this.metrics.rightToLeft ? this.width - x - w : x;
	}

	/**
	 * `side` for the pixel whose left edge is at view x, which is what a pointer reports: seen from
	 * the right that edge is the pixel's end, and a hair less is still inside.
	 */
	private under(x: number): number {
		return this.metrics.rightToLeft ? this.side(x) - HAIR : x;
	}

	/** The cell area (no headers) in view coordinates. */
	get cells(): Box {
		const { cellsW, headerH } = this;
		return { x: this.side(this.headerW, cellsW), y: headerH, w: cellsW, h: this.cellsH };
	}

	/** The box of a quadrant in view coordinates, clipped to the element. */
	box(q: Quadrant): Box {
		const fw = Math.min(this.frozenW, this.cellsW);
		const fh = Math.min(this.frozenH, this.cellsH);
		const left = q === 'corner' || q === 'left';
		const top = q === 'corner' || q === 'top';
		const w = left ? fw : Math.max(0, this.cellsW - fw);
		return {
			x: this.side(this.headerW + (left ? 0 : fw), w),
			y: this.headerH + (top ? 0 : fh),
			w,
			h: top ? fh : Math.max(0, this.cellsH - fh),
		};
	}

	/** Plane offset of a quadrant: a box at plane (x, y) shows at the quadrant's box + (x - ox, y - oy). */
	origin(q: Quadrant): { ox: number; oy: number } {
		const scrollX = q === 'main' || q === 'top';
		const scrollY = q === 'main' || q === 'left';
		return {
			ox: planeX(this.metrics, scrollX ? this.mainOx : this.fixedOx, this.box(q).w),
			oy: scrollY ? this.mainOy : this.fixedOy,
		};
	}

	/** Which fixed-pane layout this is. */
	get mode(): 'split' | 'freeze' | 'none' {
		return this.split ? 'split' : this.fRows > 0 || this.fCols > 0 ? 'freeze' : 'none';
	}

	/** How far into the columns the scrolling panes start. */
	get mainOx(): number {
		return this.split ? this.scrollLeft : this.fixedOx + this.frozenW + this.scrollLeft;
	}
	get mainOy(): number {
		return this.split ? this.scrollTop : this.fixedOy + this.frozenH + this.scrollTop;
	}

	/** The quadrant a cell is painted in. */
	quadrantOf(row: number, col: number): Quadrant {
		const top = row < this.fRows;
		const left = col < this.fCols;
		return top ? (left ? 'corner' : 'top') : left ? 'left' : 'main';
	}

	/** View x of a column's left edge. */
	colX(col: number): number {
		return this.side(this.colLead(col), this.metrics.colWidth(col));
	}

	/** View x of something `w` wide, `gap` pixels after the edge a column starts at. */
	colEdge(col: number, gap = 0, w = 0): number {
		return this.side(this.colLead(col) + gap, w);
	}

	/** View x of something `w` wide, `gap` pixels after the edge a box ends at. */
	past(box: Pick<Box, 'x' | 'w'>, gap: number, w = 0): number {
		return this.side(this.side(box.x, box.w) + box.w + gap, w);
	}

	/** Distance of a column from the edge the columns start at. */
	private colLead(col: number): number {
		const left = this.metrics.colLeft(col);
		if (this.split)
			return (
				this.headerW +
				this.splitPos(
					left,
					this.scrollLeft,
					this.split.left,
					this.frozenW,
					this.metrics.colWidth(col),
				)
			);
		return this.headerW + left - this.fixedOx - (col < this.fCols ? 0 : this.scrollLeft);
	}

	rowY(row: number): number {
		const top = this.metrics.rowTop(row);
		if (this.split)
			return (
				this.headerH +
				this.splitPos(
					top,
					this.scrollTop,
					this.split.top,
					this.frozenH,
					this.metrics.rowHeight(row),
				)
			);
		return this.headerH + top - this.fixedOy - (row < this.fRows ? 0 : this.scrollTop);
	}

	/** Offset in a cell area of a plane position: in the main pane when it shows it, else in the fixed one. */
	private splitPos(at: number, main: number, fixed: number, bar: number, size: number): number {
		const inFixed = bar > 0 && at >= fixed && at + size <= fixed + bar;
		const inMain = at + size > main && at - main >= 0;
		if (inFixed && !inMain) return at - fixed;
		return bar + at - main;
	}

	/** View rectangle of a range (spanning panes is approximated from its top-left cell's pane). */
	rangeBox(range: CellRange): Box {
		const y = this.rowY(range.start.row);
		const w = this.metrics.colLeft(range.end.col + 1) - this.metrics.colLeft(range.start.col);
		const h = this.metrics.rowTop(range.end.row + 1) - this.metrics.rowTop(range.start.row);
		return { x: this.side(this.colLead(range.start.col), w), y, w, h };
	}

	/** The plane position (the sheet's own pixels, at this zoom) under a view point in the cells. */
	planeAt(x: number, y: number): { x: number; y: number } {
		const cy = Math.max(0, y - this.headerH);
		const py = this.split
			? cy < this.frozenH
				? cy + this.split.top
				: cy - this.frozenH + this.scrollTop
			: this.fixedOy + cy + (cy < this.frozenH ? 0 : this.scrollTop);
		return { x: planeX(this.metrics, this.columnsAt(x)), y: py };
	}

	/** How far into the columns a view x is (clamped into the cell area). */
	private columnsAt(x: number, lead = this.side(x)): number {
		const cx = Math.max(0, lead - this.headerW);
		const fixed = this.under(x) - this.headerW < this.frozenW;
		if (this.split) return fixed ? cx + this.split.left : cx - this.frozenW + this.scrollLeft;
		return this.fixedOx + cx + (fixed ? 0 : this.scrollLeft);
	}

	/** Column under a view x (clamped into the cell area). */
	colAtX(x: number): number {
		return this.metrics.colAt(this.columnsAt(x, this.under(x)));
	}

	rowAtY(y: number): number {
		const cy = Math.max(0, y - this.headerH);
		if (this.split && cy < this.frozenH) return this.metrics.rowAt(cy + this.split.top);
		if (this.split) return this.metrics.rowAt(cy - this.frozenH + this.scrollTop);
		return this.metrics.rowAt(this.fixedOy + cy + (cy < this.frozenH ? 0 : this.scrollTop));
	}

	hit(x: number, y: number): Hit {
		if (x < 0 || y < 0 || x > this.width || y > this.height)
			return { area: 'outside', row: -1, col: -1 };
		const inHeaderX = this.under(x) < this.headerW;
		const inHeaderY = y < this.headerH;
		if (inHeaderX && inHeaderY) return { area: 'corner', row: -1, col: -1 };
		if (inHeaderY) return { area: 'col-header', row: -1, col: this.colAtX(x) };
		if (inHeaderX) return { area: 'row-header', row: this.rowAtY(y), col: -1 };
		return { area: 'cell', row: this.rowAtY(y), col: this.colAtX(x) };
	}

	/**
	 * Pane under the pointer, including frozen panes; independent of overlapping split cells. As in
	 * the file, the `left` panes are the ones the columns start in, in either direction.
	 */
	paneAt(x: number, y: number): SplitPaneName | undefined {
		if (this.mode === 'none') return undefined;
		const right = this.frozenW > 0 && this.under(x) >= this.headerW + this.frozenW;
		const bottom = this.frozenH > 0 && y >= this.headerH + this.frozenH;
		return bottom ? (right ? 'bottomRight' : 'bottomLeft') : right ? 'topRight' : 'topLeft';
	}

	/**
	 * A column border near `x` in the column header (for resizing): the column that ends within
	 * `slop` pixels, or undefined.
	 */
	colBorderAt(x: number, slop = 4): number | undefined {
		const col = this.colAtX(x);
		const at = this.side(x);
		const start = this.colLead(col);
		if (Math.abs(at - start - this.metrics.colWidth(col)) <= slop) return col;
		if (Math.abs(at - start) <= slop && col > 0) {
			let prev = col - 1;
			while (prev > 0 && this.metrics.colWidth(prev) === 0) prev--;
			return prev;
		}
		return undefined;
	}

	rowBorderAt(y: number, slop = 3): number | undefined {
		const row = this.rowAtY(y);
		const bottom = this.rowY(row) + this.metrics.rowHeight(row);
		if (Math.abs(y - bottom) <= slop) return row;
		const top = this.rowY(row);
		if (Math.abs(y - top) <= slop && row > 0) {
			let prev = row - 1;
			while (prev > 0 && this.metrics.rowHeight(prev) === 0) prev--;
			return prev;
		}
		return undefined;
	}
}

/** Row header width for the largest row number in view (Excel grows it with the digits). */
export function rowHeaderWidth(lastRow: number, zoom: number): number {
	const digits = String(lastRow + 1).length;
	return Math.round((Math.max(2, digits) * 7 + 12) * (zoom / 100));
}

export const columnHeaderHeight = (zoom: number): number => Math.round(20 * (zoom / 100));

/**
 * The first column (or row) edge at or after scroll offset `need`, so a scroll that reveals a cell
 * leaves whole columns at the frozen boundary as Excel does instead of cutting one in half.
 */
function firstEdgeFrom(
	at: (px: number) => number,
	start: (index: number) => number,
	need: number,
	frozen: number,
): number {
	const index = at(need + frozen);
	const edge = start(index) - frozen;
	return edge >= need ? edge : start(index + 1) - frozen;
}

/** The scroll offsets that bring a cell fully into the scrolling pane, or undefined if it is visible. */
export function scrollToReveal(
	g: GridGeometry,
	row: number,
	col: number,
): { left: number; top: number } {
	let { scrollLeft: left, scrollTop: top } = g;
	const m = g.metrics;
	if (g.split) {
		const next = revealInSplit(
			m,
			{
				x: g.split.x,
				y: g.split.y,
				left: g.split.left,
				top: g.split.top,
				mainLeft: left,
				mainTop: top,
				width: g.cellsW,
				height: g.cellsH,
			},
			row,
			col,
		);
		return { left: Math.max(0, next.left), top: Math.max(0, next.top) };
	}
	const edgeX = g.fixedOx + g.frozenW;
	const edgeY = g.fixedOy + g.frozenH;
	if (col >= g.fCols) {
		const x = m.colLeft(col) - edgeX;
		const w = m.colWidth(col);
		const viewW = Math.max(0, g.cellsW - g.frozenW);
		if (x < left) left = x;
		else if (x + w > left + viewW)
			left = Math.min(x, firstEdgeFrom(m.colAt, m.colLeft, x + w - viewW, edgeX));
	}
	if (row >= g.fRows) {
		const y = m.rowTop(row) - edgeY;
		const h = m.rowHeight(row);
		const viewH = Math.max(0, g.cellsH - g.frozenH);
		if (y < top) top = y;
		else if (y + h > top + viewH)
			top = Math.min(y, firstEdgeFrom(m.rowAt, m.rowTop, y + h - viewH, edgeY));
	}
	return { left: Math.max(0, left), top: Math.max(0, top) };
}
