/**
 * The table Draw Table makes when its rectangle is drawn on the slide itself: one cell the size of
 * the rectangle, outlined with the Draw Borders pen, for the pen to divide.
 *
 * @module render/drawn-table
 */
import type { TablePptxElement } from 'ooxml-core/pptx';

import { generateElementId } from './element-clipboard';
import { DEFAULT_TABLE_BORDER_PEN, penWidthPx } from './ribbon-galleries/table-border-pen';
import type { TableBorderPen } from './ribbon-galleries/gallery-types';

/** PowerPoint's "No Style, No Grid": only the pen's own lines show. */
const NO_STYLE_NO_GRID = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}';

/** A rectangle with a shorter side than this on the screen is a slip of the pointer, not a table. */
export const MIN_DRAWN_TABLE_PX = 8;

export function newDrawnTable(
	bounds: Pick<TablePptxElement, 'x' | 'y' | 'width' | 'height'>,
	pen: TableBorderPen = DEFAULT_TABLE_BORDER_PEN,
): TablePptxElement {
	const width = penWidthPx(pen.weight);
	const line = { width, color: pen.color, dash: pen.dash };
	return {
		type: 'table',
		id: generateElementId(),
		name: 'Table',
		...bounds,
		tableData: {
			columnWidths: [1],
			rows: [
				{
					height: bounds.height,
					cells: [
						{
							text: '',
							style: {
								borderTopWidth: line.width,
								borderTopColor: line.color,
								borderTopDash: line.dash,
								borderBottomWidth: line.width,
								borderBottomColor: line.color,
								borderBottomDash: line.dash,
								borderLeftWidth: line.width,
								borderLeftColor: line.color,
								borderLeftDash: line.dash,
								borderRightWidth: line.width,
								borderRightColor: line.color,
								borderRightDash: line.dash,
							},
						},
					],
				},
			],
			tableStyleId: NO_STYLE_NO_GRID,
		},
	};
}
