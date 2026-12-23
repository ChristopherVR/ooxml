/**
 * Table Design > Draw Borders > Draw Table and Eraser. Each is a toggle: while it is on, the
 * ribbon button runs `dom/table-draw-tool.ts` on the slide, and each finished stroke comes back
 * as the pick `stroke`, whose action is a {@link TableStrokeAction}, or a {@link TableRectAction} for
 * a rectangle drawn beside the tables. The cells it changes are
 * worked out in core (`table-draw.ts`), drawn with the Draw Borders pen.
 *
 * @module render/ribbon-galleries/table-draw-galleries
 */

import { onDemand } from '../../on-demand-loader';
import type { RibbonGalleryModule } from './gallery-module';
import type { TableDrawTool } from './gallery-types';
import { tablePenOf } from './table-border-pen';

/** A stroke over one table, in fractions of the drawn table's box, left and top at 0. */
export interface TableStrokeAction {
	elementId: string;
	/** x0, y0, x1, y1. */
	stroke: readonly number[];
	/** Every row edge, the outer ones included. */
	rows: readonly number[];
	/** How close, in the same fractions, counts as on a line. */
	snap: readonly number[];
}

/** A rectangle drawn on the slide where no table is, in screen px. */
export interface TableRectAction {
	/** x, y, width, height, from the slide's top left corner. */
	rect: readonly number[];
	/** The width each table of the slide is drawn at, which tells the zoom. */
	tables: Readonly<Record<string, number>>;
}

function toolModule(
	id: 'tableDrawTable' | 'tableEraser',
	tool: TableDrawTool,
	key: string,
	label: string,
	iconPath: string,
	hint: string,
): RibbonGalleryModule {
	const labelKey = `pptx.gallery.tableDesign.${key}`;
	const module: RibbonGalleryModule = {
		build(ctx) {
			const store = ctx.tablePen;
			const pressed = store?.tool() === tool;
			return {
				id,
				labelKey,
				label,
				disabled: !store || ctx.element?.type !== 'table',
				command: {
					iconPath,
					large: true,
					hintKey: `${labelKey}.hint`,
					hint,
					pressed,
					...(store &&
						pressed && {
							canvasTool: {
								tool,
								color: tablePenOf(ctx).color,
								end: () => store.setTool(null),
							},
						}),
				},
				...(store && {
					live: {
						subscribe: (listener) => store.subscribe(listener),
						rebuild: () => module.build(ctx),
					},
				}),
				sections: [
					{
						id: 'command',
						columns: 1,
						tileWidth: 0,
						tileHeight: 0,
						items: [{ id: 'run', labelKey, label, previewSvg: '', applied: false }],
					},
				],
			};
		},
		apply(itemId, ctx, action) {
			const store = ctx.tablePen;
			if (itemId === 'run') {
				store?.setTool(store.tool() === tool ? null : tool);
				return null;
			}
			// A stroke comes from the tool, which brings the code that draws it.
			return itemId === 'stroke' ? (onDemand()?.tableStrokePatch(action, tool, ctx) ?? null) : null;
		},
	};
	return module;
}

export const TABLE_DRAW_TABLE_COMMAND = toolModule(
	'tableDrawTable',
	'draw',
	'drawTable',
	'Draw Table',
	'M3 3h9v9H3zM3 7.5h9M7.5 3v9M17.5 9.5 11 16l-3 1 1-3 6.5-6.5z',
	'Drag across the table to draw cell borders, rows and columns, or beside it to draw a new table',
);

export const TABLE_ERASER_COMMAND = toolModule(
	'tableEraser',
	'erase',
	'eraser',
	'Eraser',
	'M8 16 3.5 11.5 11 4l5.5 5.5L10 16zM7 8l5.5 5.5M8 16h9',
	'Click or drag along a line of the table to remove it',
);
