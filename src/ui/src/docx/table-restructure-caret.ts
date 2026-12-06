// Where the caret goes after a merge-aware table command: in the new row or column, in the cell
// left where rows or columns went, or in the merged or split cell, as in Word.
import { closeRect } from 'ooxml-core/docx/ui';
import type { Table } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Selection, TextSelection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { tableCaret } from './table-edit-transaction';
import { slotsOf } from './table-restructure';
import type { RestructureCommand, RestructureContext } from './table-restructure-commands';

function cellCaret(
	tr: Transaction,
	table: ProseMirrorNode,
	tablePos: number,
	cell: ProseMirrorNode | undefined,
): Selection {
	let pos = tablePos + 2;
	table.forEach((row, rowOffset) =>
		row.forEach((node, offset) => {
			if (node === cell) pos = tablePos + rowOffset + offset + 2;
		}),
	);
	let textStart: number | undefined;
	cell?.forEach((block, offset) => {
		if (block.isTextblock) textStart ??= pos + offset + 2;
	});
	return textStart === undefined
		? Selection.near(tr.doc.resolve(pos + 1), 1)
		: TextSelection.create(tr.doc, textStart);
}

export function selectionAfterRestructure(
	tr: Transaction,
	ctx: RestructureContext,
	action: RestructureCommand,
	table: ProseMirrorNode,
	outcome: Table,
	caret: EditorView['state']['selection']['$head'],
): Selection {
	const { tablePos, rect } = ctx;
	if (
		action === 'rowBefore' ||
		action === 'rowAfter' ||
		action === 'columnBefore' ||
		action === 'columnAfter'
	)
		return tableCaret(tr, table, tablePos, caret);
	const slots = slotsOf(table);
	const cellAt = (row: number, column: number) =>
		slots[row]?.find((slot) => slot.col <= column && column < slot.col + slot.span)?.cell;
	if (action === 'deleteRow' && rect.firstRow >= table.childCount)
		return Selection.near(tr.doc.resolve(tablePos + table.nodeSize), 1);
	if (action === 'deleteRow' || action === 'deleteColumn') {
		const cell =
			action === 'deleteRow'
				? cellAt(rect.firstRow, 0)
				: cellAt(0, Math.min(rect.firstCol, (outcome.grid?.length ?? 1) - 1));
		return cellCaret(tr, table, tablePos, cell);
	}
	if (
		action === 'splitCell' ||
		action === 'deleteCellsUp' ||
		action === 'insertCellsDown' ||
		action === 'deleteCellsLeft' ||
		action === 'insertCellsRight'
	)
		return cellCaret(tr, table, tablePos, cellAt(rect.firstRow, rect.firstCol));
	const closed = closeRect(ctx.skeleton, ctx.mergeRect);
	return cellCaret(tr, table, tablePos, closed && cellAt(closed.firstRow, closed.firstCol));
}
