/**
 * Table Design > Borders: No Border, All Borders, Outside Borders, Inside Borders, the four
 * single edges, Inside Horizontal, Inside Vertical and the two diagonals, applied to the
 * selected cell range, or to the whole table when the table frame is selected.
 *
 * An outside edge is also written on the neighbouring cell's matching edge, so the two cells
 * that share a grid line agree. The line is the Draw Borders pen's (Pen Style, Pen Weight and Pen
 * Color, `table-border-pen.ts`); a diagonal takes its weight and colour (the cell model keeps no
 * diagonal dash). As in PowerPoint, an entry whose edges the selection already carries shows as
 * chosen, and choosing it again removes them. The entries show as a labelled list.
 *
 * @module render/ribbon-galleries/table-borders-gallery
 */
import { CELL_LINE_KEYS } from 'ooxml-core/pptx';
import type { PptxTableCellStyle } from 'ooxml-core/pptx';
import {
	NO_TABLE_EDGE,
	tableEdgeDrawn,
	withTableEdge,
} from 'ooxml-core/pptx/editor/render/table-cell-edges';
import type { TableEdgeLine } from 'ooxml-core/pptx/editor/render/table-cell-edges';

import type { RibbonGalleryModule } from './gallery-module';
import type { RibbonGalleryContext, TableBorderPen } from './gallery-types';
import { BORDER_ENTRIES as ENTRIES, borderTile as tile } from './table-border-entries';
import type { BorderEntry as Entry, Diagonal, EdgeClass, Side } from './table-border-entries';
import { penWidthPx, tablePenOf } from './table-border-pen';
import { mapCellStyles, selectionBounds, type TableSelectionBounds } from './table-layout-ops';

function penLine(pen: TableBorderPen): TableEdgeLine {
	return { width: penWidthPx(pen.weight), color: pen.color, dash: pen.dash };
}

function diagonalDrawn(style: PptxTableCellStyle | undefined, diagonal: Diagonal): boolean {
	const width = style?.[CELL_LINE_KEYS[diagonal].width];
	return typeof width === 'number' && width > 0;
}

/** Which edges of cell (row, column) the entry draws, and with what line. */
function edgesFor(
	entry: Entry,
	range: TableSelectionBounds,
	row: number,
	column: number,
	line: TableEdgeLine,
): Array<[Side, TableEdgeLine]> {
	const has = (edge: EdgeClass) => entry.edges.includes(edge);
	const inRows = row >= range.minRow && row <= range.maxRow;
	const inColumns = column >= range.minColumn && column <= range.maxColumn;
	const out: Array<[Side, TableEdgeLine]> = [];
	if (inRows && inColumns) {
		const top = row === range.minRow ? has('outsideTop') : has('insideH');
		const bottom = row === range.maxRow ? has('outsideBottom') : has('insideH');
		const left = column === range.minColumn ? has('outsideLeft') : has('insideV');
		const right = column === range.maxColumn ? has('outsideRight') : has('insideV');
		if (top) out.push(['top', line]);
		if (bottom) out.push(['bottom', line]);
		if (left) out.push(['left', line]);
		if (right) out.push(['right', line]);
		return out;
	}
	// The neighbour across an outside edge takes the same line on the edge it shares.
	if (inColumns && row === range.minRow - 1 && has('outsideTop')) out.push(['bottom', line]);
	if (inColumns && row === range.maxRow + 1 && has('outsideBottom')) out.push(['top', line]);
	if (inRows && column === range.minColumn - 1 && has('outsideLeft')) out.push(['right', line]);
	if (inRows && column === range.maxColumn + 1 && has('outsideRight')) out.push(['left', line]);
	return out;
}

/** `line` on the entry's edges, or with `remove` the edges taken away (a diagonal included). */
function restyleFor(
	entry: Entry,
	range: TableSelectionBounds,
	line: TableEdgeLine,
	remove: boolean,
) {
	const clear = remove || entry.id === 'noBorder';
	const drawWith = clear ? NO_TABLE_EDGE : line;
	return (row: number, column: number, style: PptxTableCellStyle | undefined) => {
		let next: PptxTableCellStyle | undefined;
		for (const [side, edgeLine] of edgesFor(entry, range, row, column, drawWith)) {
			next = withTableEdge(next ?? style, side, edgeLine);
		}
		const inRange =
			row >= range.minRow &&
			row <= range.maxRow &&
			column >= range.minColumn &&
			column <= range.maxColumn;
		if (inRange && entry.diagonal && !clear) {
			const keys = CELL_LINE_KEYS[entry.diagonal];
			next = { ...(next ?? style) };
			next[keys.width] = line.width;
			next[keys.color] = line.color;
		}
		const diagonals: Diagonal[] =
			entry.id === 'noBorder'
				? ['diagonalDown', 'diagonalUp']
				: clear && entry.diagonal
					? [entry.diagonal]
					: [];
		if (inRange && diagonals.length > 0) {
			next = { ...(next ?? style) };
			for (const diagonal of diagonals) {
				delete next[CELL_LINE_KEYS[diagonal].width];
				delete next[CELL_LINE_KEYS[diagonal].color];
			}
		}
		return next;
	};
}

/**
 * True when every edge the entry would draw on the selection is drawn already (PowerPoint's
 * checked entry, which a pick removes). No Border, and an entry with nothing to draw on the
 * selection (Inside Horizontal on one row), never are.
 */
function carries(entry: Entry, range: TableSelectionBounds, ctx: RibbonGalleryContext): boolean {
	const data = ctx.element?.type === 'table' ? ctx.element.tableData : undefined;
	if (!data || entry.id === 'noBorder') return false;
	let checked = 0;
	for (let row = range.minRow; row <= range.maxRow; row++) {
		for (let column = range.minColumn; column <= range.maxColumn; column++) {
			const style = data.rows[row]?.cells[column]?.style;
			if (entry.diagonal) {
				if (!diagonalDrawn(style, entry.diagonal)) return false;
				checked++;
				continue;
			}
			for (const [side] of edgesFor(entry, range, row, column, NO_TABLE_EDGE)) {
				if (!tableEdgeDrawn(style, side)) return false;
				checked++;
			}
		}
	}
	return checked > 0;
}

function tableRange(ctx: RibbonGalleryContext): TableSelectionBounds | null {
	const data = ctx.element?.type === 'table' ? ctx.element.tableData : undefined;
	if (!data || data.rows.length === 0) {
		return null;
	}
	const selected = selectionBounds(ctx.selectedTableCells ?? []);
	if (selected) {
		return selected;
	}
	const columns = Math.max(...data.rows.map((row) => row.cells.length));
	return { minRow: 0, maxRow: data.rows.length - 1, minColumn: 0, maxColumn: columns - 1 };
}

export const TABLE_BORDERS_GALLERY: RibbonGalleryModule = {
	build(ctx) {
		const range = tableRange(ctx);
		return {
			id: 'tableBorders',
			labelKey: 'pptx.gallery.tableDesign.borders',
			label: 'Borders',
			disabled: ctx.element?.type !== 'table',
			sections: [
				{
					id: 'borders',
					list: true,
					columns: 1,
					tileWidth: 20,
					tileHeight: 20,
					items: ENTRIES.map((entry) => ({
						id: entry.id,
						labelKey: `pptx.gallery.tableDesign.border.${entry.id}`,
						label: entry.label,
						previewSvg: tile(entry),
						applied: range !== null && carries(entry, range, ctx),
					})),
				},
			],
		};
	},
	apply(itemId, ctx) {
		const element = ctx.element;
		const entry = ENTRIES.find((candidate) => candidate.id === itemId);
		const range = tableRange(ctx);
		if (element?.type !== 'table' || !entry || !range) {
			return null;
		}
		const remove = carries(entry, range, ctx);
		return mapCellStyles(element, restyleFor(entry, range, penLine(tablePenOf(ctx)), remove));
	},
};
