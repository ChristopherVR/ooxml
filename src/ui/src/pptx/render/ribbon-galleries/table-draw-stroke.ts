/**
 * What a finished Draw Table or Eraser stroke does to its table. Loaded with the tool
 * (`on-demand.ts`).
 *
 * @module render/ribbon-galleries/table-draw-stroke
 */
import type { TablePptxElement } from 'ooxml-core/pptx';
import { drawTableStroke, eraseTableStroke } from 'ooxml-core/pptx/editor/render/table-draw';

import { newDrawnTable } from '../drawn-table';
import { canInteractWithElement } from '../element-locks';
import type {
	RibbonGalleryApplyResult,
	RibbonGalleryContext,
	TableDrawTool,
} from './gallery-types';
import { penWidthPx, tablePenOf } from './table-border-pen';
import type { TableRectAction, TableStrokeAction } from './table-draw-galleries';

const MAX_ACTION_LENGTH = 100_000;

const numbers = (list: unknown, length?: number): list is number[] =>
	Array.isArray(list) &&
	(length === undefined || list.length === length) &&
	list.every((entry) => typeof entry === 'number' && Number.isFinite(entry));

function readAction(action: string | undefined): Partial<TableStrokeAction & TableRectAction> {
	if (!action || action.length > MAX_ACTION_LENGTH) return {};
	try {
		const value: unknown = JSON.parse(action);
		return value && typeof value === 'object' ? value : {};
	} catch {
		return {};
	}
}

function isStroke(value: Partial<TableStrokeAction>): value is TableStrokeAction {
	return (
		typeof value.elementId === 'string' &&
		numbers(value.stroke, 4) &&
		numbers(value.snap, 2) &&
		numbers(value.rows)
	);
}

/** The table a rectangle beside the tables makes, at the zoom the selected table is drawn at. */
function drawnTable(
	{ rect, tables }: Partial<TableRectAction>,
	ctx: RibbonGalleryContext,
): TablePptxElement | undefined {
	const known = ctx.element;
	const drawn = known && tables && Object.hasOwn(tables, known.id) ? tables[known.id] : undefined;
	if (!known || !numbers(rect, 4) || !numbers([drawn]) || !((drawn ?? 0) > 0)) return undefined;
	const [x, y, width, height] = rect.map((value) => (value * known.width) / drawn!) as [
		number,
		number,
		number,
		number,
	];
	return width > 0 && height > 0
		? newDrawnTable({ x, y, width, height }, tablePenOf(ctx))
		: undefined;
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
	const stroke = readAction(action);
	if (stroke.rect) {
		const element = tool === 'draw' ? drawnTable(stroke, ctx) : undefined;
		return element ? { kind: 'insertElement', element } : null;
	}
	const table = isStroke(stroke) ? tableById(ctx, stroke.elementId) : undefined;
	if (!isStroke(stroke) || !table) return null;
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
