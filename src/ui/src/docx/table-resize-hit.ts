// Finds the column or row border under the pointer, in Draft and in Print Layout, and where the
// grid lines of the table around it are drawn.
import { readCellSpacingView } from 'ooxml-core/docx/ui';
import { twipsFromPixels } from 'ooxml-core/units';
import type { EditorView } from 'prosemirror-view';
import type { Box, BoxSide } from './table-freeform-geometry';
import { drawnCells, hitCell, scaleOf, type CellHit } from './table-freeform-hit';
import { gridOf, slotsOf } from './table-restructure';

/** How near a border counts, in screen pixels: a little inside the cell margin, off the text. */
export const BORDER_REACH_PX = 3;
/** Drawn columns this close to the stored grid (a pixel and a half) are the stored ones. */
export const SAME_WIDTH_TWIPS = 24;
/** One drawn column this close to the stored one (half a pixel) is that one, rounded. */
const ROUNDING_TWIPS = 8;
/** What a press resizes or selects itself. */
const OWN_POINTER =
	'button, a[href], input, textarea, select, img, svg, canvas, [role="button"], .dve-picture, .dve-print-picture';

/** A border of a table that can be dragged. */
export interface TableBorder {
	hit: CellHit;
	kind: 'column' | 'row';
	/** The grid line of a column border, or the row above a row border. */
	index: number;
	/** Where the border is, in screen pixels across (columns) or down (rows). */
	at: number;
	/** Screen pixels per layout pixel. */
	scale: number;
}

const contains = (box: Box, x: number, y: number, reach: number) =>
	x >= box.left - reach &&
	x <= box.right + reach &&
	y >= box.top - reach &&
	y <= box.bottom + reach;

/**
 * The cell of a nested table at a point, if there is one: Print Layout lets the pointer through
 * those, and on the editing surface a point on their lower edge is in the cell around them.
 */
function nestedCell(cell: HTMLElement, x: number, y: number): HTMLElement {
	const inside = cell.matches('td')
		? cell.querySelectorAll<HTMLElement>('td')
		: cell
				.closest('.dve-print-row')
				?.querySelectorAll<HTMLElement>('.dve-print-nested-table .dve-print-cell');
	let found = cell;
	// Document order has the innermost table last.
	for (const nested of inside ?? [])
		if (contains(nested.getBoundingClientRect(), x, y, BORDER_REACH_PX)) found = nested;
	return found;
}

/** The cell at a point, or the nearest one just beside it (the outer half of a table's edge). */
function cellNear(view: EditorView, canvas: HTMLElement, x: number, y: number, reach: number) {
	const root = canvas.getRootNode() as Document | ShadowRoot;
	const inStory = Boolean(view.dom.closest('.dve-header-footer-editor'));
	const around = [
		[0, 0],
		[-reach, 0],
		[reach, 0],
		[0, -reach],
	] as const;
	for (const [dx, dy] of around) {
		const target = root.elementFromPoint?.(x + dx, y + dy);
		if (!target || !canvas.contains(target)) continue;
		if (target.closest(OWN_POINTER)) return undefined;
		const cell = target.closest<HTMLElement>('td, .dve-print-cell');
		// An open header, footer or note is edited where it is shown; the drawn pages are the text's.
		if (cell && inStory && !view.dom.contains(cell)) return undefined;
		if (cell) return hitCell(view, nestedCell(cell, x, y));
	}
	return undefined;
}

/** The page is whole pixels wide: the zoom is exact there. */
const pageScale = ({ element }: CellHit): number =>
	scaleOf(element.closest<HTMLElement>('.dve-print-page, .dve-paper') ?? element);

/** The border on `side` of a cell. */
export function borderOf(hit: CellHit, side: Exclude<BoxSide, 'top'>): TableBorder | undefined {
	const slot = slotsOf(hit.table)[hit.row]?.[hit.index];
	if (!slot) return undefined;
	const scale = pageScale(hit);
	if (side === 'bottom') {
		const rows = Number(slot.cell.attrs.rowspan) || 1;
		const index = Math.min(hit.table.childCount, hit.row + rows) - 1;
		return { hit, kind: 'row', index, at: hit.box.bottom, scale };
	}
	const start = side === (hit.rtl ? 'right' : 'left');
	return {
		hit,
		kind: 'column',
		index: slot.col + (start ? 0 : slot.span),
		at: hit.box[side],
		scale,
	};
}

/** The border of a table within reach of a point. */
export function borderAt(
	view: EditorView,
	canvas: HTMLElement,
	x: number,
	y: number,
	reach = BORDER_REACH_PX,
): TableBorder | undefined {
	const hit = cellNear(view, canvas, x, y, reach);
	if (!hit) return undefined;
	const { box } = hit;
	const sides = [
		['left', Math.abs(x - box.left)],
		['right', Math.abs(x - box.right)],
		['bottom', Math.abs(y - box.bottom)],
	] as const;
	const [side, distance] = sides.reduce((best, next) => (next[1] < best[1] ? next : best));
	if (distance <= reach) return borderOf(hit, side);
	// The upper border of a cell is the lower one of the row above it; the table's own stays.
	if (Math.abs(y - box.top) > reach || !hit.row) return undefined;
	const above = borderOf(hit, 'bottom');
	return above && { ...above, index: hit.row - 1, at: box.top };
}

/**
 * The table's grid columns in twips as they are drawn: those of its grid when they are the same
 * (AutoFit, a width in percent or a table of another editor can draw them otherwise). Undefined
 * only when what is drawn does not tell.
 */
export function drawnColumns(
	view: EditorView,
	{ hit, scale }: Pick<TableBorder, 'hit' | 'scale'>,
): number[] | undefined {
	const stored = gridOf(hit.table);
	const { tableLayout, widthPercent, layoutGrid } = hit.table.attrs;
	// A fixed table has the columns of its layout, whatever view draws it.
	if (tableLayout === 'fixed' && !widthPercent && stored) {
		const laidOut = typeof layoutGrid === 'string' ? (JSON.parse(layoutGrid) as number[]) : stored;
		// A column that came or went leaves the layout grid behind until the next layout.
		return laidOut.length === stored.length ? laidOut : stored;
	}
	const slots = slotsOf(hit.table);
	const columns = stored?.length ?? Math.max(...slots.map((row) => row.at(-1)!.col + 1));
	const spacing = readCellSpacingView(hit.table.attrs.cellSpacingView)?.twips ?? 0;
	const gap = (spacing / 15) * scale;
	const lines = new Map<number, number>();
	for (const drawn of drawnCells(view, hit)) {
		const cell = drawn.hit();
		const slot = cell && slots[cell.row]?.[cell.index];
		if (!slot) continue;
		const [end, start] = hit.rtl
			? [-drawn.box.left, -drawn.box.right]
			: [drawn.box.right, drawn.box.left];
		// The space around a cell belongs to its columns, twice as much at the table's edges.
		const last = slot.col + slot.span;
		lines.set(slot.col, start - gap * (slot.col ? 1 : 2));
		lines.set(last, end + gap * (last < columns ? 1 : 2));
	}
	const [first, final] = [lines.get(0), lines.get(columns)];
	if (first === undefined || final === undefined) return undefined;
	const known = [...lines].sort((a, b) => a[0] - b[0]);
	const widths: number[] = [];
	known.slice(1).forEach(([to, right], index) => {
		const [from, left] = known[index]!;
		const width = twipsFromPixels((right - left) / scale);
		// Columns no cell on this page shows alone share what is drawn as the grid has them.
		const shares = Array.from({ length: to - from }, (_, k) => stored?.[from + k] || 1);
		const total = shares.reduce((sum, share) => sum + share, 0);
		for (const share of shares) widths.push(Math.max(1, Math.round((width * share) / total)));
	});
	if (stored?.every((width, k) => Math.abs(width - widths[k]!) <= SAME_WIDTH_TWIPS)) return stored;
	// Columns too narrow for the space around their cells cannot be what is drawn.
	if (widths.some((width) => width <= 4 * spacing)) return undefined;
	return widths.map((width, k) => {
		const own = stored?.[k] ?? width;
		return Math.abs(width - own) <= ROUNDING_TWIPS ? own : width;
	});
}

/**
 * A drawn cell of the table at `tablePos`, for a command instead of a pointer: on the drawn `pages`
 * in Print Layout, or else on the editing surface. Undefined when no page with the table is drawn.
 */
export function drawnTableAt(
	view: EditorView,
	tablePos: number,
	pages: HTMLElement | undefined,
): Pick<TableBorder, 'hit' | 'scale'> | undefined {
	const surface = view.nodeDOM(tablePos);
	const ids = new Set<unknown>();
	for (const row of view.state.doc.nodeAt(tablePos)?.children ?? [])
		for (const cell of row.children) ids.add(cell.firstChild?.attrs.id);
	const cells = pages
		? [...pages.querySelectorAll<HTMLElement>('.dve-print-cell')].filter(({ dataset }) =>
				ids.has(dataset.mergeOrigin ?? dataset.tableCellParagraph),
			)
		: surface instanceof HTMLElement
			? surface.querySelectorAll('td')
			: [];
	for (const cell of cells) {
		const hit = hitCell(view, cell);
		if (hit?.tablePos === tablePos) return { hit, scale: pageScale(hit) };
	}
	return undefined;
}
