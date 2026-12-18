/**
 * Table Layout > Select: Select Cell, Select Column, Select Row and Select Table, each as the cell
 * selection the editing canvas already keeps (the cursor cell plus a range), expanded across any
 * merged cells it touches. The pick returns a `tableSelection` result; the binding stores it as its
 * table cell selection, so the other Table Layout commands then act on it. It edits nothing.
 *
 * @module render/ribbon-galleries/table-select-gallery
 */
import { computeSelectionRect, rectToCells } from '../table-merge';
import type { RibbonGalleryModule } from './gallery-module';
import type { RibbonGalleryContext } from './gallery-types';

type Scope = 'cell' | 'column' | 'row' | 'table';

const ENTRIES: ReadonlyArray<{ id: Scope; label: string; icon: string }> = [
	{ id: 'cell', label: 'Select Cell', icon: 'M5 5h10v10H5z' },
	{ id: 'column', label: 'Select Column', icon: 'M3 3h14v14H3zM8 3v14M13 3v14M8 3h5v14H8z' },
	{ id: 'row', label: 'Select Row', icon: 'M3 3h14v14H3zM3 8h14M3 13h14M3 8v5h14V8z' },
	{ id: 'table', label: 'Select Table', icon: 'M3 3h14v14H3zM3 8h14M3 13h14M8 3v14M13 3v14' },
];

function tile(path: string): string {
	return `<svg xmlns="http://www.w3.org/2000/svg" width="36" height="30" viewBox="-8 -5 36 30" role="img" aria-hidden="true"><path d="${path}" fill="none" stroke="currentColor" stroke-width="1.2"/></svg>`;
}

/** The cell the selection grows from: the cursor cell, else the first cell. */
function anchorOf(ctx: RibbonGalleryContext): { row: number; column: number } {
	return ctx.selectedTableCells?.[0] ?? { row: 0, column: 0 };
}

export const TABLE_SELECT_GALLERY: RibbonGalleryModule = {
	build(ctx) {
		return {
			id: 'tableSelect',
			labelKey: 'pptx.gallery.tableLayout.select',
			label: 'Select',
			disabled: ctx.element?.type !== 'table' || !ctx.element.tableData,
			sections: [
				{
					id: 'scope',
					columns: 1,
					tileWidth: 36,
					tileHeight: 30,
					list: true,
					items: ENTRIES.map((entry) => ({
						id: entry.id,
						labelKey: `pptx.gallery.tableLayout.select.${entry.id}`,
						label: entry.label,
						previewSvg: tile(entry.icon),
						applied: false,
					})),
				},
			],
		};
	},
	apply(itemId, ctx) {
		const element = ctx.element;
		const scope = ENTRIES.find((entry) => entry.id === itemId)?.id;
		if (element?.type !== 'table' || !element.tableData || !scope) {
			return null;
		}
		const data = element.tableData;
		const lastRow = data.rows.length - 1;
		const lastColumn = (data.rows[0]?.cells.length ?? 0) - 1;
		if (lastRow < 0 || lastColumn < 0) {
			return null;
		}
		const at = anchorOf(ctx);
		const row = Math.min(Math.max(at.row, 0), lastRow);
		const column = Math.min(Math.max(at.column, 0), lastColumn);
		const [r0, c0, r1, c1] = {
			cell: [row, column, row, column],
			column: [0, column, lastRow, column],
			row: [row, 0, row, lastColumn],
			table: [0, 0, lastRow, lastColumn],
		}[scope];
		const cells = rectToCells(computeSelectionRect(r0, c0, r1, c1, data));
		return {
			kind: 'tableSelection',
			elementId: element.id,
			rowIndex: r0,
			columnIndex: c0,
			...(cells.length > 1 && { selectedCells: cells }),
		};
	},
};
