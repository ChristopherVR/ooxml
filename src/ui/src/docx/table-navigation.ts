import { Selection, TextSelection, type Command, type EditorState } from 'prosemirror-state';
import type { Node as ProseMirrorNode, ResolvedPos } from 'prosemirror-model';
import { slotsOf } from './table-restructure';
import { canExecuteTableCommand, executeTableCommand } from './table-commands';
import { endsSection, joinIntoTable } from './table-join-text';

/** Depth of the innermost table cell holding the position, or -1 outside a table. */
function cellDepth($pos: ResolvedPos): number {
	for (let depth = $pos.depth; depth > 0; depth--)
		if ($pos.node(depth).type.name === 'tableCell') return depth;
	return -1;
}

/** Depth of the outermost table around the position, or -1 outside a table. */
function outerTableDepth($pos: ResolvedPos): number {
	for (let depth = 1; depth <= $pos.depth; depth++)
		if ($pos.node(depth).type.name === 'table') return depth;
	return -1;
}

/**
 * Start position (before the cell node) of every cell of the table, in reading order. A table
 * nested in a cell contributes its cells right after the cell that holds it, as Word's Tab does.
 */
function cellPositions(table: ProseMirrorNode, start: number): number[] {
	const positions: number[] = [];
	let rowPos = start;
	table.forEach((row) => {
		let cellPos = rowPos + 1;
		row.forEach((cell) => {
			positions.push(cellPos);
			let childPos = cellPos + 1;
			cell.forEach((child) => {
				if (child.type.name === 'table') positions.push(...cellPositions(child, childPos + 1));
				childPos += child.nodeSize;
			});
			cellPos += cell.nodeSize;
		});
		rowPos += row.nodeSize;
	});
	return positions;
}

/** Positions of the outermost table's cells for the selection, or none outside a table. */
function positionsAround($pos: ResolvedPos): number[] {
	const depth = outerTableDepth($pos);
	return depth < 0 ? [] : cellPositions($pos.node(depth), $pos.start(depth));
}

/**
 * Backspace at the start of a cell and Delete at its end leave the cell as it is, and so does
 * Backspace after a table: they would join the cell's text with what is around it. Delete before a
 * table takes an empty paragraph away and moves the text of any other into the first cell, as in
 * Word. A paragraph that ends a section stays.
 */
export function keepCells(direction: 1 | -1): Command {
	return (state, dispatch) => {
		const { doc, selection, tr } = state;
		const { $head, empty } = selection;
		const { parent } = $head;
		const forward = direction === 1;
		if (!empty || !parent.isTextblock || $head.parentOffset !== (forward ? parent.content.size : 0))
			return false;
		const [from, to] = [$head.before(), $head.after()];
		const next = forward ? doc.resolve(to).nodeAfter : doc.resolve(from).nodeBefore;
		if (next ? next.type.name !== 'table' : $head.node(-1).type.name !== 'tableCell') return false;
		if (!next || !forward || !dispatch || endsSection(doc, parent)) return true;
		if (parent.childCount) {
			const joined = joinIntoTable(state);
			if (joined) dispatch(joined);
			return true;
		}
		tr.delete(from, to);
		dispatch(tr.setSelection(Selection.near(tr.doc.resolve(from))).scrollIntoView());
		return true;
	};
}

/** Select the whole text of the cell that starts at `pos`, as Word does when Tab enters a cell. */
function selectCell(state: EditorState, pos: number): TextSelection {
	const cell = state.doc.nodeAt(pos)!;
	const from = TextSelection.near(state.doc.resolve(pos + 1), 1);
	// A cell holding a nested table selects only the text before it; the nested cells follow.
	let end = pos + cell.nodeSize - 1;
	let childPos = pos + 1;
	cell.forEach((child) => {
		if (child.type.name === 'table') end = Math.min(end, childPos);
		childPos += child.nodeSize;
	});
	const to = TextSelection.near(state.doc.resolve(end), -1);
	return TextSelection.create(state.doc, from.from, Math.max(from.from, to.to));
}

/**
 * Word's Tab and Shift+Tab inside a table: move to the next or previous cell in reading order and
 * select its text. Tab in the last cell adds a row when the table's structure may change; a
 * structure-locked table (merged cells) keeps the caret where it is. Cells of nested tables take
 * part in the reading order, and Tab in the last nested cell continues in the enclosing table.
 */
export function cellTab(direction: 1 | -1): Command {
	return (state, dispatch, view) => {
		if (view && !view.editable) return false;
		const { $from } = state.selection;
		const depth = cellDepth($from);
		if (depth < 0) return false;
		const positions = positionsAround($from);
		const index = positions.indexOf($from.before(depth));
		const target = positions[index + direction];
		if (target !== undefined) {
			if (dispatch) dispatch(state.tr.setSelection(selectCell(state, target)).scrollIntoView());
			return true;
		}
		if (direction === 1 && view && canExecuteTableCommand(view, 'rowAfter') && dispatch) {
			executeTableCommand(view, 'rowAfter');
			// The table is rebuilt; go to the first cell of its new last row, which in a merged
			// table need not have as many cells as the row the caret is in.
			const rebuilt = view.state;
			const $caret = rebuilt.selection.$from;
			const rebuiltDepth = cellDepth($caret);
			if (rebuiltDepth >= 2) {
				const table = $caret.node(rebuiltDepth - 2);
				const last = table.lastChild;
				const first = last?.firstChild
					? $caret.before(rebuiltDepth - 2) + 1 + table.content.size - last.nodeSize + 1
					: undefined;
				if (first !== undefined)
					view.dispatch(rebuilt.tr.setSelection(selectCell(rebuilt, first)).scrollIntoView());
			}
			return true;
		}
		return true;
	};
}

/** The position before the cell of `table` that shows in column `column` of row `row`. */
function cellInColumn(table: ProseMirrorNode, start: number, row: number, column: number) {
	const slot = slotsOf(table)[row]?.find(({ col, span }) => col <= column && column < col + span);
	let found: number | undefined;
	table.forEach((rowNode, rowOffset) =>
		rowNode.forEach((cell, offset) => {
			if (cell === slot?.cell) found = start + rowOffset + 1 + offset;
		}),
	);
	return found;
}

/**
 * The up and down keys on the first or last line of a cell: the cell above or below in the same
 * column, or the text outside the table, as in Word. Browsers go through the cells of a row instead.
 */
export function cellVertical(direction: 1 | -1): Command {
	return (state, dispatch, view) => {
		const { $from, empty } = state.selection;
		const depth = cellDepth($from);
		if (!view || !empty || depth < 2 || !$from.parent.isTextblock) return false;
		const down = direction === 1;
		const cell = $from.node(depth);
		if ($from.index(depth) !== (down ? cell.childCount - 1 : 0)) return false;
		if (!view.endOfTextblock(down ? 'down' : 'up')) return false;
		const table = $from.node(depth - 2);
		const slots = slotsOf(table);
		const row = slots.findIndex((entries) => entries.some((slot) => slot.cell === cell));
		const own = slots[row]?.find((slot) => slot.cell === cell);
		if (!own) return false;
		const next = down ? row + (Number(cell.attrs.rowspan) || 1) : row - 1;
		const start = $from.start(depth - 2);
		const outside = next < 0 || next >= table.childCount;
		const target = outside ? undefined : cellInColumn(table, start, next, own.col);
		if (!outside && target === undefined) return false;
		if (!dispatch) return true;
		const { doc, tr } = state;
		const edge = outside
			? down
				? $from.after(depth - 2)
				: $from.before(depth - 2)
			: target! + (down ? 1 : doc.nodeAt(target!)!.nodeSize - 1);
		const near = Selection.near(doc.resolve(edge), direction);
		// Straight up or down from the caret, in the line there.
		const line = view.coordsAtPos(near.head);
		const left = view.coordsAtPos($from.pos).left;
		const at = view.posAtCoords({ left, top: (line.top + line.bottom) / 2 });
		const $at = at && doc.resolve(at.pos);
		const same = $at && $at.parent === near.$head.parent && $at.parent.isTextblock;
		dispatch(tr.setSelection(same ? TextSelection.create(doc, at.pos) : near).scrollIntoView());
		return true;
	};
}
