// Table commands for merged and nested tables, and the merge and split commands for any table.
// The table node is turned into the core model, the core structure edit (ooxml-core table-structure)
// runs on it, and the result replaces the table in one undoable step.
import {
	RESTRUCTURE_TABLE_META,
	closeRect,
	deleteCellsShiftLeft,
	deleteCellsShiftUp,
	deleteColumns,
	deleteRow,
	insertCellsShiftDown,
	insertCellsShiftRight,
	insertSelectedColumns,
	insertSelectedRows,
	isSharedDocument,
	mergeCells,
	wordYjsPluginKey,
	tableGrid,
	type GridRect,
	type IdFactory,
} from 'ooxml-core/docx/ui';
import type { Table } from 'ooxml-core/docx';
import { Selection, TextSelection } from 'prosemirror-state';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { schema } from './schema';
import { dispatchTableEdit } from './table-edit-transaction';
import { nodeFromResult, skeletonOf, slotsOf, type Slot } from './table-restructure';
import { insertSharedColumns, insertSharedRows } from './table-shared-edits';
import { selectionAfterRestructure } from './table-restructure-caret';
import { splitDimensions, splitSelection, type Split } from './table-restructure-split';

export type { Split } from './table-restructure-split';

export type RestructureCommand =
	| 'rowBefore'
	| 'rowAfter'
	| 'deleteRow'
	| 'columnBefore'
	| 'columnAfter'
	| 'deleteColumn'
	| 'mergeCells'
	| 'splitCell'
	| 'deleteCellsUp'
	| 'insertCellsDown'
	| 'deleteCellsLeft'
	| 'insertCellsRight';

/**
 * The commands that work on the grid of any table, a plain one included. Inserted rows and columns
 * go through it so that their cells copy their neighbours' formatting, as in Word.
 */
const GRID_COMMANDS: ReadonlySet<RestructureCommand> = new Set([
	'rowBefore',
	'rowAfter',
	'columnBefore',
	'columnAfter',
	'mergeCells',
	'splitCell',
	'deleteCellsUp',
	'insertCellsDown',
	'deleteCellsLeft',
	'insertCellsRight',
]);
export const isGridCommand = (action: string): action is RestructureCommand =>
	GRID_COMMANDS.has(action as RestructureCommand);

export interface RestructureContext {
	table: ProseMirrorNode;
	tablePos: number;
	nested: boolean;
	skeleton: Table;
	/** The cells the selection touches, with their row and position in the row. */
	selected: { slot: Slot; index: number }[];
	rect: GridRect;
	mergeRect: GridRect;
}

/** The innermost table around the selection, when the structure commands can edit it. */
export function restructureContext(
	view: EditorView,
	includePlain = false,
	selection: Selection = view.state.selection,
): RestructureContext | undefined {
	const { $from, ranges } = selection;
	let depth = $from.depth;
	while (depth > 0 && $from.node(depth).type !== schema.nodes.table) depth--;
	if (depth <= 0 || $from.depth < depth + 2) return undefined;
	const table = $from.node(depth);
	if (!table.attrs.restructurable && (!includePlain || table.attrs.structureEditable === false))
		return undefined;
	const last = ranges.at(-1)?.$to;
	if (!last || last.depth < depth + 2 || last.node(depth) !== table) return undefined;
	const tablePos = $from.before(depth);
	const skeleton = skeletonOf(table);
	if (!tableGrid(skeleton)) return undefined;
	const slots = slotsOf(table);
	const positions = new Map<ProseMirrorNode, number>();
	table.forEach((row, rowOffset) =>
		row.forEach((cell, cellOffset) =>
			positions.set(cell, tablePos + 1 + rowOffset + 1 + cellOffset),
		),
	);
	const selected: RestructureContext['selected'] = [];
	slots.forEach((row) =>
		row.forEach((slot, index) => {
			const pos = positions.get(slot.cell);
			if (slot.offset || pos === undefined) return;
			if (ranges.some(({ $from, $to }) => $from.pos < pos + slot.cell.nodeSize && $to.pos > pos))
				selected.push({ slot, index });
		}),
	);
	const first = selected[0];
	const final = selected.at(-1);
	if (!first || !final) return undefined;
	const rect = boundsOf(selected);
	return {
		table,
		tablePos,
		nested: $from.node(depth - 1).type === schema.nodes.tableCell,
		skeleton,
		selected,
		rect,
		// A drag or Shift+Arrow range defines the corners of the chosen rectangle.
		mergeRect: selection instanceof TextSelection ? boundsOf([first, final]) : rect,
	};
}

function boundsOf(selected: RestructureContext['selected']): GridRect {
	const rect: GridRect = { firstRow: Infinity, lastRow: -1, firstCol: Infinity, lastCol: -1 };
	for (const { slot } of selected) {
		rect.firstRow = Math.min(rect.firstRow, slot.row);
		rect.lastRow = Math.max(rect.lastRow, slot.row + (Number(slot.cell.attrs.rowspan) || 1) - 1);
		rect.firstCol = Math.min(rect.firstCol, slot.col);
		rect.lastCol = Math.max(rect.lastCol, slot.col + slot.span - 1);
	}
	return rect;
}

/** Whether the merged-table commands (not the rectangular-table ones) own this table. */
export function usesRestructure(ctx: RestructureContext | undefined): boolean {
	return Boolean(ctx && (ctx.nested || ctx.table.attrs.structureEditable === false));
}

/**
 * With the cursor in one cell Word goes by its first row, also when it is merged with those below;
 * a cell that is selected as a whole (its `mergeRect` is the `rect`) counts with all its rows.
 */
const cursorRow = ({ selected, rect, mergeRect }: RestructureContext): number | undefined =>
	selected.length === 1 && mergeRect !== rect ? rect.firstRow : undefined;

type Outcome = Table | 'table' | undefined;

function compute(
	ctx: RestructureContext,
	action: RestructureCommand,
	newId: IdFactory,
	split?: Split,
): Outcome {
	const { skeleton, rect } = ctx;
	switch (action) {
		case 'rowBefore':
		case 'rowAfter':
			return insertSelectedRows(
				skeleton,
				placesOf(ctx),
				action === 'rowBefore' ? 'above' : 'below',
				newId,
				cursorRow(ctx) !== undefined,
			);
		case 'deleteRow': {
			let table: Table = skeleton;
			const last = cursorRow(ctx) ?? rect.lastRow;
			for (let r = last; r >= rect.firstRow; r--) {
				const next = deleteRow(table, r);
				if (!next) return 'table';
				table = next;
			}
			return table;
		}
		case 'columnBefore':
		case 'columnAfter': {
			// Left and right are as seen, the other way round than the cells of a right-to-left table.
			const before = (action === 'columnBefore') !== Boolean(ctx.table.attrs.rightToLeft);
			return insertSelectedColumns(skeleton, placesOf(ctx), before ? 'left' : 'right', newId);
		}
		case 'deleteColumn':
			// Taking out every cell takes the table with it; a refused edit stays refused.
			return slotsOf(ctx.table)
				.flat()
				.every(({ col, span }) => col <= rect.lastCol && col + span > rect.firstCol)
				? 'table'
				: deleteColumns(skeleton, rect.firstCol, rect.lastCol);
		case 'mergeCells': {
			if (ctx.selected.length < 2) return undefined;
			const closed = closeRect(skeleton, ctx.mergeRect);
			return closed && mergeCells(skeleton, closed, newId);
		}
		case 'splitCell': {
			const size = split ?? splitDimensions(splitInput(ctx));
			return size && splitSelection(splitInput(ctx), size, newId);
		}
		case 'deleteCellsUp':
			return deleteCellsShiftUp(skeleton, ctx.mergeRect, newId);
		case 'insertCellsDown':
			return insertCellsShiftDown(skeleton, ctx.mergeRect, newId);
		// Word leaves the rows short of the grid (gridAfter) for these two.
		case 'deleteCellsLeft':
			return deleteCellsShiftLeft(skeleton, ctx.mergeRect);
		case 'insertCellsRight':
			return insertCellsShiftRight(skeleton, ctx.mergeRect, newId);
	}
}

/** The cells of the chosen rectangle: a drag over several rows also runs through those beside it. */
const placesOf = ({ selected, mergeRect: { firstCol, lastCol } }: RestructureContext) =>
	selected
		.filter(({ slot }) => slot.col + slot.span > firstCol && slot.col <= lastCol)
		.map(({ slot, index }) => ({ row: slot.row, index }));

/**
 * The rows of the selected cells when several are selected, or one as a whole, in the table at
 * `tablePos`: a cursor or text inside one cell is none.
 */
export function selectedCellRows(view: EditorView, tablePos: number, edge: number) {
	const ctx = restructureContext(view, true);
	if (!ctx || ctx.tablePos !== tablePos) return undefined;
	if (ctx.selected.length === 1 && ctx.mergeRect !== ctx.rect) return undefined;
	const { firstCol, lastCol } = ctx.mergeRect;
	const rows = new Set<number>();
	for (const { slot } of ctx.selected) {
		if (slot.col + slot.span <= firstCol || slot.col > lastCol) continue;
		if (slot.col !== edge && slot.col + slot.span !== edge) continue;
		const height = Number(slot.cell.attrs.rowspan) || 1;
		for (let row = slot.row; row < slot.row + height; row++) rows.add(row);
	}
	return rows;
}

const splitInput = (ctx: RestructureContext) => ({
	skeleton: ctx.skeleton,
	cells: ctx.selected.map(({ slot, index }) => ({ row: slot.row, index })),
	mergeRect: ctx.mergeRect,
});

/** Whether `action` applies to the table around the selection (a dry run of the edit). */
export function canRestructure(
	ctx: RestructureContext,
	action: RestructureCommand,
	split?: Split,
): boolean {
	let serial = 0;
	const outcome = compute(ctx, action, () => `probe-${++serial}`, split);
	return outcome !== undefined;
}

/** The size the Split Cells dialog starts from, or undefined when nothing can be split. */
export function splitTarget(view: EditorView): Split | undefined {
	const ctx = restructureContext(view, true);
	return ctx && splitDimensions(splitInput(ctx));
}

/** Applies `action` to the table around the selection; false when it cannot be applied. */
export function executeRestructure(
	view: EditorView,
	action: RestructureCommand,
	newId: IdFactory,
	split?: Split,
): boolean {
	const ctx = restructureContext(view, GRID_COMMANDS.has(action));
	if (!ctx || !view.editable) return false;
	return replaceTable(view, ctx, compute(ctx, action, newId, split), newId, action);
}

/**
 * Applies a table edit computed from the table around the selection (Distribute Rows and Columns),
 * through the merge-aware writer; false when it cannot be applied.
 */
export function restructureWith(
	view: EditorView,
	edit: (ctx: RestructureContext) => Table | undefined,
	newId: IdFactory,
): boolean {
	const ctx = restructureContext(view);
	if (!ctx || !view.editable) return false;
	return replaceTable(view, ctx, edit(ctx), newId, 'splitCell');
}

/** Prepare an edit at explicit cell endpoints without disturbing the live selection. */
export function cellEditTransaction(
	view: EditorView,
	ctx: RestructureContext,
	newId: IdFactory,
	split?: Split,
) {
	const action = split ? 'splitCell' : 'mergeCells';
	return tableTransaction(view, ctx, compute(ctx, action, newId, split), newId, action);
}

function replaceTable(
	view: EditorView,
	ctx: RestructureContext,
	outcome: Outcome,
	newId: IdFactory,
	action: RestructureCommand,
): boolean {
	const transaction = tableTransaction(view, ctx, outcome, newId, action);
	if (!transaction) return false;
	dispatchTableEdit(view, transaction.scrollIntoView());
	return true;
}

function tableTransaction(
	view: EditorView,
	ctx: RestructureContext,
	outcome: Outcome,
	newId: IdFactory,
	action: RestructureCommand,
) {
	if (!outcome) return;
	const { tablePos, table } = ctx;
	let replacement: ProseMirrorNode | undefined;
	if (outcome === 'table') replacement = schema.nodes.paragraph.create({ id: newId() });
	else replacement = nodeFromResult(table, outcome, ctx.nested);
	if (!replacement) return;
	if (isSharedDocument(view.state) && outcome !== 'table') {
		const { tr } = view.state;
		const room = !!wordYjsPluginKey.getState(view.state);
		if (action === 'rowBefore')
			return insertSharedRows(tr, ctx, replacement, ctx.rect.firstRow, room);
		// A shared table has no merged cells.
		if (action === 'rowAfter')
			return insertSharedRows(tr, ctx, replacement, ctx.rect.lastRow + 1, room);
		if (action === 'columnBefore' || action === 'columnAfter')
			return insertSharedColumns(tr, ctx, replacement);
	}
	const transaction = view.state.tr.replaceWith(tablePos, tablePos + table.nodeSize, replacement);
	transaction.setMeta(RESTRUCTURE_TABLE_META, true);
	transaction.setSelection(
		outcome === 'table'
			? Selection.near(transaction.doc.resolve(tablePos + 1))
			: selectionAfterRestructure(
					transaction,
					ctx,
					action,
					replacement,
					outcome,
					view.state.selection.$head,
				),
	);
	return transaction;
}
