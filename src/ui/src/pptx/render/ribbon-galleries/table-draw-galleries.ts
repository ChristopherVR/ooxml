/**
 * Table Design > Draw Borders > Draw Table and Eraser. Each is a toggle: while it is on, the
 * ribbon button runs `dom/table-draw-tool.ts` on the slide, and each finished stroke comes back
 * as the pick `stroke`, whose action is a {@link TableStrokeAction}. The cells it changes are
 * worked out in core (`table-draw.ts`), drawn with the Draw Borders pen.
 *
 * @module render/ribbon-galleries/table-draw-galleries
 */
import type { TablePptxElement } from 'ooxml-core/pptx';
import { drawTableStroke, eraseTableStroke } from 'ooxml-core/pptx/editor/render/table-draw';

import { canInteractWithElement } from '../element-locks';
import type { RibbonGalleryModule } from './gallery-module';
import type { RibbonGalleryContext, TableDrawTool } from './gallery-types';
import { penWidthPx, tablePenOf } from './table-border-pen';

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

const MAX_ACTION_LENGTH = 100_000;

function readStroke(action: string | undefined): TableStrokeAction | undefined {
	if (!action || action.length > MAX_ACTION_LENGTH) return undefined;
	try {
		const value = JSON.parse(action) as Partial<TableStrokeAction> | null;
		const numbers = (list: unknown, length?: number) =>
			Array.isArray(list) &&
			(length === undefined || list.length === length) &&
			list.every((entry) => typeof entry === 'number' && Number.isFinite(entry));
		return value &&
			typeof value.elementId === 'string' &&
			numbers(value.stroke, 4) &&
			numbers(value.snap, 2) &&
			numbers(value.rows)
			? (value as TableStrokeAction)
			: undefined;
	} catch {
		return undefined;
	}
}

function tableById(ctx: RibbonGalleryContext, id: string): TablePptxElement | undefined {
	const found =
		ctx.element?.id === id ? ctx.element : ctx.activeSlide?.elements.find((el) => el.id === id);
	return found?.type === 'table' && canInteractWithElement(found, 'select') ? found : undefined;
}

function strokeTable(
	table: TablePptxElement,
	{ stroke, rows, snap }: TableStrokeAction,
	tool: TableDrawTool,
	ctx: RibbonGalleryContext,
): TablePptxElement {
	const data = table.tableData;
	if (!data) return table;
	const total = data.columnWidths.reduce((sum, width) => sum + width, 0) || 1;
	const columns = [0];
	for (const width of data.columnWidths) columns.push(columns.at(-1)! + width / total);
	const rtl = Boolean(data.rtl);
	const [x0, y0, x1, y1] = stroke as [number, number, number, number];
	const line = { x0: rtl ? 1 - x0 : x0, y0, x1: rtl ? 1 - x1 : x1, y1 };
	const grid = { columns, rows, snapX: snap[0]!, snapY: snap[1]!, rtl };
	if (tool === 'erase') return eraseTableStroke(table, line, grid);
	const pen = tablePenOf(ctx);
	return drawTableStroke(table, line, grid, {
		width: penWidthPx(pen.weight),
		color: pen.color,
		dash: pen.dash,
	});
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
			const stroke = itemId === 'stroke' ? readStroke(action) : undefined;
			const table = stroke && tableById(ctx, stroke.elementId);
			if (!stroke || !table) return null;
			const next = strokeTable(table, stroke, tool, ctx);
			if (next === table) return null;
			return {
				kind: 'element',
				elementId: table.id,
				patch: {
					tableData: next.tableData,
					...(next.rawXml !== table.rawXml && { rawXml: next.rawXml }),
				} as Partial<TablePptxElement>,
			};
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
	'Drag across the table to draw cell borders, rows and columns',
);

export const TABLE_ERASER_COMMAND = toolModule(
	'tableEraser',
	'erase',
	'eraser',
	'Eraser',
	'M8 16 3.5 11.5 11 4l5.5 5.5L10 16zM7 8l5.5 5.5M8 16h9',
	'Click or drag along a line of the table to remove it',
);
