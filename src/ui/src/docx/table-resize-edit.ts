// Writes a moved column or row border into the document. Only attributes change (the grid, the widths
// of the cells and the table, a row's height), so what is typed in the table meanwhile stays, in a
// shared document too, and Track Changes records one formatting change of the table.
import type { Table } from 'ooxml-core/docx';
import {
	cellKeyOf,
	isSharedDocument,
	RESTRUCTURE_TABLE_META,
	type ColumnDragMode,
	type MovedColumnEdge,
	type WordTableTools,
} from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Selection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core';
import type { LocalizationKey } from './localization';
import { dispatchTableEdit, tableCaret } from './table-edit-transaction';
import { nodeFromResult, skeletonOf, slotsOf } from './table-restructure';
import { selectedCellRows } from './table-restructure-commands';

export interface TableAt {
	table: ProseMirrorNode;
	tablePos: number;
	nested: boolean;
}

export interface ColumnDrag {
	edge: number;
	deltaTwips: number;
	mode: ColumnDragMode;
	widths?: readonly number[] | undefined;
	snapTwips?: number;
	/** The rows of the selected cells, when only their border moves. */
	rows?: ReadonlySet<number> | undefined;
}

/** The narrowest a cell gets by dragging, past its side margins. */
const BARE_CELL_TWIPS = 60;

/**
 * The table of a drag as the document has it now: someone else can have typed before or in it since.
 * Undefined when its rows and columns are no longer those that were dragged.
 */
export function presentTable(doc: ProseMirrorNode, at: TableAt): TableAt | undefined {
	if (doc.nodeAt(at.tablePos) === at.table) return at;
	const frame = ({ attrs, children }: ProseMirrorNode) =>
		JSON.stringify([
			attrs.grid,
			children.map((row) =>
				row.children.map((cell) => [cellKeyOf(cell), cell.attrs.colspan, cell.attrs.rowspan]),
			),
		]);
	let found: TableAt | undefined;
	doc.descendants((node, tablePos) => {
		if (node.type === at.table.type && node.attrs.id === at.table.attrs.id)
			found ??= { ...at, table: node, tablePos };
		return !found && !node.isTextblock;
	});
	return found && frame(found.table) === frame(at.table) ? found : undefined;
}

/** Why the borders of `table`, in the text or the open header, footer or note, cannot be dragged now. */
export function tableResizeReason(
	core: EditorCore,
	table: ProseMirrorNode,
): LocalizationKey | undefined {
	const { protection } = core.model;
	const view = core.targetView();
	const inStory = view !== core.view;
	if (
		!view?.editable ||
		!(inStory ? core.host.canEditOutsideBody() : core.canEditBody()) ||
		(protection?.enforced && protection.edit !== 'trackedChanges')
	)
		return 'tableTab.resizeLocked';
	// The table commands do nothing there either while others edit too.
	if (inStory && core.collab.active) return 'tableTab.editable';
	if (table.attrs.structureEditable !== false) return undefined;
	if (core.collab.active) return 'tableTab.shared';
	return table.attrs.restructurable ? undefined : 'tableTab.rectangular';
}

/** Whether a drag must leave every cell's span: a cell that spans other columns is no formatting change. */
const keepsGrid = (core: EditorCore): boolean => core.recordsChanges() || core.collab.active;

/**
 * The rows of a border when it moves for the selected cells only, as in Word: those that are
 * selected beside it, unless it is a border of none of them, or every row is. Where the grid has to
 * stay, a border that no other row has is the whole one too. The start edge is the whole table's.
 */
export function draggedRows(
	core: EditorCore,
	{ table, tablePos }: TableAt,
	edge: number,
	row: number,
): ReadonlySet<number> | undefined {
	const view = core.targetView();
	const rows = edge && view ? selectedCellRows(view, tablePos, edge) : undefined;
	if (!rows?.has(row)) return undefined;
	const keep = keepsGrid(core);
	const all = slotsOf(table).every(
		(slots, index) =>
			rows.has(index) ||
			(keep && !slots.some(({ col, span }) => col === edge || col + span === edge)),
	);
	return all ? undefined : rows;
}

/** Why the border of only some rows cannot be dragged now. */
export const rowsResizeReason = (core: EditorCore): LocalizationKey | undefined =>
	keepsGrid(core) ? 'tableTab.resizeCells' : undefined;

const number = (value: unknown) => (typeof value === 'number' ? value : undefined);

/** The model of a table node with what places it and sizes it. */
export function sizedTable(table: ProseMirrorNode): Table {
	const { attrs } = table;
	const [widthTwips, widthPercent, indentTwips] = [
		number(attrs.widthTwips),
		number(attrs.widthPercent),
		number(attrs.indentTwips ?? attrs.styleIndentTwips),
	];
	const alignment = attrs.alignment ?? attrs.styleAlignment;
	return {
		...skeletonOf(table),
		...(widthTwips !== undefined && { widthTwips }),
		...(widthPercent !== undefined && { widthPercent }),
		...(indentTwips !== undefined && { indentTwips }),
		...(alignment && { alignment }),
		...(attrs.tableStyleId && { style: attrs.tableStyleId }),
	} as Table;
}

/** The room a cell keeps: its side margins and a little more. */
function narrowest(table: ProseMirrorNode): number {
	const { cellMargins, inheritedCellMargins } = table.attrs;
	const margins = [inheritedCellMargins, cellMargins].reduce<{ left?: number; right?: number }>(
		(all, json) => (typeof json === 'string' ? { ...all, ...JSON.parse(json) } : all),
		{},
	);
	return (margins.left ?? 108) + (margins.right ?? 108) + BARE_CELL_TWIPS;
}

interface ColumnEdit {
	travel(drag: ColumnDrag): number;
	result(drag: ColumnDrag): MovedColumnEdge | undefined;
}

/** The core edit of a drag: how far it goes (for the guide), and the table it leaves. */
export function columnEdit(core: EditorCore, tools: WordTableTools, at: TableAt): ColumnEdit {
	const model = sizedTable(at.table);
	const keepGrid = keepsGrid(core);
	const minTwips = narrowest(at.table);
	const move = ({ widths, rows: _rows, ...drag }: ColumnDrag) => ({
		...drag,
		minTwips,
		...(widths && { widths }),
	});
	const { tableStyles } = core.model;
	return {
		travel: (drag: ColumnDrag) =>
			(drag.rows
				? tools.cellEdgeTravel(model, { ...move(drag), rows: drag.rows })
				: tools.columnEdgeTravel(model, { ...move(drag), keepGrid })) ?? 0,
		result: (drag: ColumnDrag) =>
			drag.rows
				? tools.moveCellEdge(model, { ...move(drag), rows: drag.rows }, tableStyles)
				: tools.moveColumnEdge(model, { ...move(drag), keepGrid }, tableStyles),
	};
}

function assign(tr: Transaction, pos: number, node: ProseMirrorNode, attrs: object): void {
	for (const [key, value] of Object.entries(attrs))
		if (JSON.stringify(node.attrs[key] ?? null) !== JSON.stringify(value ?? null))
			tr.setNodeAttribute(pos, key, value ?? null);
}

/** Dispatches as one undo step; false when the document refused it. */
function commit(view: EditorView, tr: Transaction, { table, tablePos }: TableAt): boolean {
	const before = view.state.doc;
	const isLocked = (node: ProseMirrorNode) => node.attrs.structureEditable === false;
	// A table pasted into a cell of a table with merged cells changes that table too.
	const $table = before.resolve(tablePos);
	const inLocked = Array.from({ length: $table.depth }, (_, at) => $table.node(at + 1)).some(
		isLocked,
	);
	if (isLocked(table) || (inLocked && !isSharedDocument(view.state)))
		tr.setMeta(RESTRUCTURE_TABLE_META, true);
	dispatchTableEdit(view, tr);
	return !tr.docChanged || view.state.doc !== before;
}

/** Applies a moved column border; false when the document refused it. */
export function applyColumnMove(
	core: EditorCore,
	tools: WordTableTools,
	at: TableAt,
	drag: ColumnDrag,
): boolean {
	const view = core.targetView();
	const moved = columnEdit(core, tools, at).result(drag);
	if (!view || !moved) return true;
	const { table, tablePos, nested } = at;
	const next = moved.table;
	const own = table.attrs;
	const attrs = {
		grid: JSON.stringify(next.grid),
		// Every cell now has the width of its columns.
		layoutGrid: null,
		widthTwips: next.widthTwips ?? null,
		widthPercent: next.widthPercent ?? null,
		// An indent the style gives stays the style's.
		indentTwips:
			next.indentTwips === (own.indentTwips ?? own.styleIndentTwips ?? undefined)
				? own.indentTwips
				: (next.indentTwips ?? null),
	};
	const { tr, selection } = view.state;
	if (moved.regridded) {
		const node = nodeFromResult(table, next, nested);
		if (!node) return false;
		const placed = node.type.create({ ...node.attrs, ...attrs }, node.content, node.marks);
		tr.replaceWith(tablePos, tablePos + table.nodeSize, placed);
		const { $head } = selection;
		// The same cells stay selected, so that their border can be dragged on, unless a merge came apart.
		if (placed.nodeSize === table.nodeSize)
			tr.setSelection(Selection.fromJSON(tr.doc, selection.toJSON()));
		else if ($head.pos > tablePos && $head.pos < tablePos + table.nodeSize)
			tr.setSelection(tableCaret(tr, placed, tablePos, $head));
		tr.setMeta(RESTRUCTURE_TABLE_META, true);
		return commit(view, tr, at);
	}
	assign(tr, tablePos, table, attrs);
	const slots = slotsOf(table);
	table.forEach((row, rowOffset, rowIndex) => {
		const rowPos = tablePos + 1 + rowOffset;
		const properties = next.rowProperties?.[rowIndex];
		if (row.attrs.properties && properties) assign(tr, rowPos, row, { properties });
		row.forEach((cell, offset) => {
			const index = slots[rowIndex]!.findIndex((slot) => slot.cell === cell && !slot.offset);
			const width = next.rows[rowIndex]?.[index]?.widthTwips;
			assign(tr, rowPos + 1 + offset, cell, { widthTwips: width ?? null, widthPercent: null });
		});
	});
	return commit(view, tr, at);
}

/** Gives a row the height its lower border was dragged to; false when the document refused it. */
export function applyRowHeight(
	core: EditorCore,
	tools: WordTableTools,
	at: TableAt,
	row: number,
	heightTwips: number,
): boolean {
	const view = core.targetView();
	const node = at.table.maybeChild(row);
	if (!view || !node) return true;
	let pos = at.tablePos + 1;
	for (let index = 0; index < row; index++) pos += at.table.child(index).nodeSize;
	const properties = tools.withRowHeight(node.attrs.properties, heightTwips);
	const { tr } = view.state;
	assign(tr, pos, node, { properties, heightPx: Number(properties.heightTwips) / 15 });
	return commit(view, tr, at);
}
