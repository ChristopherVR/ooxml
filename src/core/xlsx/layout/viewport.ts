import { MAX_COL, MAX_ROW } from '../address';
import { freezeEdges } from '../freeze';
import type { FreezePane } from '../model';
import type { GridMetrics } from './metrics';

/**
 * The scrollable pane's scroll offsets and the size of the whole cell area (frozen panes included),
 * in pixels, excluding row and column headers.
 */
export interface Viewport {
	scrollLeft: number;
	scrollTop: number;
	width: number;
	height: number;
}

export interface VisibleCells {
	/** Scrolling rows in view, ascending, hidden rows left out. */
	rows: number[];
	cols: number[];
	/** Frozen rows / columns (always painted), hidden ones left out. */
	frozenRows: number[];
	frozenCols: number[];
}

/** The visible (non-hidden) indices whose extent starts before `to`, scanning from the one at `from`. */
export function collectVisible(
	from: number,
	to: number,
	limit: number,
	at: (offset: number) => number,
	start: (i: number) => number,
	size: (i: number) => number,
	minIndex: number,
): number[] {
	const out: number[] = [];
	if (to <= from) return out;
	let i = Math.max(minIndex, at(from));
	while (i <= limit && start(i) < to) {
		if (size(i) > 0) out.push(i);
		i++;
	}
	return out;
}

function frozenList(
	from: number,
	to: number,
	size: (i: number) => number,
	limit: number,
): number[] {
	const out: number[] = [];
	for (let i = from; i < Math.min(to, limit + 1); i++) if (size(i) > 0) out.push(i);
	return out;
}

/**
 * The rows and columns to paint. With frozen panes, `scrollTop`/`scrollLeft` scroll only the area
 * below and right of the frozen rows and columns, exactly like Excel; the first scrolling row is
 * the one at `rowTop(first row below the frozen ones) + scrollTop`.
 */
export function visibleCells(
	metrics: GridMetrics,
	viewport: Viewport,
	freeze?: FreezePane,
): VisibleCells {
	const edges = freezeEdges(freeze);
	const edgeY = metrics.rowTop(edges.bottom);
	const edgeX = metrics.colLeft(edges.right);
	const frozenH = edgeY - metrics.rowTop(edges.top);
	const frozenW = edgeX - metrics.colLeft(edges.left);
	const top = edgeY + Math.max(0, viewport.scrollTop);
	const left = edgeX + Math.max(0, viewport.scrollLeft);
	const rows = collectVisible(
		top,
		top + Math.max(0, viewport.height - frozenH),
		MAX_ROW,
		metrics.rowAt,
		metrics.rowTop,
		metrics.rowHeight,
		edges.bottom,
	);
	const cols = collectVisible(
		left,
		left + Math.max(0, viewport.width - frozenW),
		MAX_COL,
		metrics.colAt,
		metrics.colLeft,
		metrics.colWidth,
		edges.right,
	);
	return {
		rows,
		cols,
		frozenRows: frozenList(edges.top, edges.bottom, metrics.rowHeight, MAX_ROW),
		frozenCols: frozenList(edges.left, edges.right, metrics.colWidth, MAX_COL),
	};
}
