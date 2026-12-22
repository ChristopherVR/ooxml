/**
 * What a finished Draw Table or Eraser stroke does to its table. Loaded with the tool
 * (`on-demand.ts`).
 *
 * @module render/ribbon-galleries/table-draw-stroke
 */
import type { TablePptxElement } from 'ooxml-core/pptx';
import { drawTableStroke, eraseTableStroke } from 'ooxml-core/pptx/editor/render/table-draw';

import { canInteractWithElement } from '../element-locks';
import type {
	RibbonGalleryApplyResult,
	RibbonGalleryContext,
	TableDrawTool,
} from './gallery-types';
import { penWidthPx, tablePenOf } from './table-border-pen';
import type { TableStrokeAction } from './table-draw-galleries';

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

/** The change of the pick `stroke`, or `null` when it does nothing. */
export function tableStrokePatch(
	action: string | undefined,
	tool: TableDrawTool,
	ctx: RibbonGalleryContext,
): RibbonGalleryApplyResult | null {
	const stroke = readStroke(action);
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
}
