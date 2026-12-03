import { staticPdfText, type PdfFontSet, type PdfVectorPage } from '../../pdf/write';
import type { PixelBox } from '../layout/anchors';
import type { CellView, EdgeView } from '../layout/types';
import { CALC_CELL_PADDING } from './calc-print';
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

/** Paint the shared frame edges over the completed worksheet background. */
export function calcPrintBorders(
	page: PdfVectorPage,
	right: number,
	bottom: number,
	slice?: { left?: number; right?: number },
) {
	const edges = new Map<string, Segment>();
	let lastColumnEdge = coordinate(right);
	const lastRowEdge = coordinate(bottom);
	const sliceLeft = slice?.left === undefined ? undefined : coordinate(slice.left);
	const sliceRight = slice?.right === undefined ? undefined : coordinate(slice.right);
	const extendRight = (right: number): void => {
		lastColumnEdge = Math.max(lastColumnEdge, coordinate(right));
	};
	const extendForSpill = (
		view: CellView,
		box: PixelBox,
		fonts: PdfFontSet,
		spillBounds: (width: number) => { right: number },
	): void => {
		if (view.wrap || view.shrink || view.hAlign !== 'left' || view.isNumber || view.rotation)
			return;
		const width = staticPdfText(view.text, { ...view.font, size: view.font.sizePx }, fonts).width;
		const right = box.x + CALC_CELL_PADDING + view.indentPx + width;
		if (right > lastColumnEdge) extendRight(Math.min(right, spillBounds(width).right));
	};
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
		const [x, y, toX, toY] = vertical ? [axis, start, axis, end] : [start, axis, end, axis];
		const trimCaps =
			!vertical && (start === sliceLeft || end === sliceRight)
				? { start: start === sliceLeft, end: end === sliceRight }
				: undefined;
		paintCellEdge(page, edge, true, x, y, toX, toY, true, trimCaps);
		// Calc's frame includes the final cell and the adjoining clip cell at these edges.
		if (edge && axis === (vertical ? lastColumnEdge : lastRowEdge))
			paintCellEdge(page, edge, true, x, y, toX, toY, true, trimCaps);
	};
	const flush = (): void => {
		const ordered = [...edges.values()].sort(
			(a, b) => Number(a.vertical) - Number(b.vertical) || a.axis - b.axis || a.start - b.start,
		);
		const lines: Segment[] = [];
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
				if (line) lines.push(line);
				line = segment;
			}
		}
		if (line) lines.push(line);
		// Calc visits frames from top to bottom; the top edge starts a vertical run.
		const top = (line: Segment) => (line.vertical ? line.start : line.axis);
		lines.sort((a, b) => top(a) - top(b) || Number(a.vertical) - Number(b.vertical));
		for (const segment of lines) paint(segment);
		edges.clear();
	};
	return { add, extendRight, extendForSpill, flush };
}
