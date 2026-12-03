import type { PdfVectorPage } from '../../pdf/write';
import type { EdgeView } from '../layout/types';
import { paintCellEdge, type CellEdgePainter } from './paint-cell';

interface Segment {
	vertical: boolean;
	axis: number;
	start: number;
	end: number;
	edge: EdgeView | undefined;
}

const sameEdge = (a: EdgeView | undefined, b: EdgeView | undefined): boolean =>
	a?.style === b?.style && a?.color === b?.color && a?.widthPx === b?.widthPx;

const coordinate = (value: number): number => Math.round(value * 10000) / 10000;

/** Calc paints the shared frame edges once over the completed worksheet background. */
export function calcPrintBorders(page: PdfVectorPage) {
	const edges = new Map<string, Segment>();
	const add: CellEdgePainter = (edge, grid, x, y, toX, toY) => {
		if (!edge && !grid) return;
		const vertical = x === toX;
		const axis = coordinate(vertical ? x : y);
		const start = coordinate(vertical ? y : x);
		const end = coordinate(vertical ? toY : toX);
		if (start === end) return;
		const key = `${vertical ? 'v' : 'h'}${axis}/${start}/${end}`;
		const existing = edges.get(key);
		if (!existing || (edge?.widthPx ?? 0) > (existing.edge?.widthPx ?? 0))
			edges.set(key, { vertical, axis, start, end, edge });
	};
	const paint = ({ vertical, axis, start, end, edge }: Segment): void => {
		if (vertical) paintCellEdge(page, edge, true, axis, start, axis, end, true);
		else paintCellEdge(page, edge, true, start, axis, end, axis, true);
	};
	const flush = (): void => {
		const ordered = [...edges.values()].sort(
			(a, b) => Number(a.vertical) - Number(b.vertical) || a.axis - b.axis || a.start - b.start,
		);
		let line: Segment | undefined;
		for (const segment of ordered) {
			if (
				line &&
				line.vertical === segment.vertical &&
				line.axis === segment.axis &&
				line.end === segment.start &&
				sameEdge(line.edge, segment.edge)
			)
				line.end = segment.end;
			else {
				if (line) paint(line);
				line = segment;
			}
		}
		if (line) paint(line);
		edges.clear();
	};
	return { add, flush };
}
