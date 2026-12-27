// Text selected from one table cell into another, or from the text around a table into it. Replacing
// it as one range would join cells and leave rows that no table can be saved with. As in Word, the
// cells stay: deleting empties them, and what is typed or pasted takes the place of the first one's.
import { Fragment, Slice, type Node, type ResolvedPos } from 'prosemirror-model';
import { Plugin, TextSelection, type Transaction } from 'prosemirror-state';

const isTable = (node: Node) => node.type.name === 'table';

/** The table that holds `$pos` below `depth`, by where it starts and ends. */
function tableBelow($pos: ResolvedPos, depth: number): [number, number] | undefined {
	for (let at = Math.max(1, depth); at <= $pos.depth; at++)
		if (isTable($pos.node(at))) return [$pos.before(at), $pos.after(at)];
	return undefined;
}

/** Where a range that ends at `$to` stops: a cell or table that it only reaches is not in it. */
function endOf($to: ResolvedPos): number {
	let end = $to.pos;
	for (let depth = $to.depth; depth && $to.start(depth) === end; depth--) end = $to.before(depth);
	return end;
}

/**
 * Puts what starts with whole blocks, or holds tables, in place of `$from` to `to` in one cell.
 * Replacing the selection would put a table that comes first outside of the cell and take the cell
 * away. A table, or a whole paragraph, at the start of a paragraph leaves no empty one before it.
 */
export function replaceInCell(tr: Transaction, $from: ResolvedPos, to: number, slice: Slice): void {
	const first = slice.content.firstChild;
	const isWhole = !slice.openStart || (first !== null && isTable(first));
	const before = isWhole && !$from.parentOffset ? $from.before() : $from.pos;
	if ($from.pos === to && before < to && !slice.openEnd) tr.insert(before, slice.content);
	else tr.replace(before, to, slice);
}

class CellTextSelection extends TextSelection {
	/** Takes away what is selected (`onlyFirst`: in the first of several cells). */
	private clear(tr: Transaction, onlyFirst: boolean): void {
		const { $from, $to, from, to } = this;
		const shared = $from.sharedDepth(to);
		const within = /^table(?:Row)?$/.test($from.node(shared).type.name);
		const depth = within ? shared : shared + 1;
		const first = tableBelow($from, within ? shared - 1 : depth);
		const last = within ? undefined : tableBelow($to, depth);
		const reached = endOf($to);
		const since = tr.steps.length;
		const map = (pos: number) => tr.mapping.slice(since).map(pos);
		let done = false;
		const empty = ([start]: readonly [number, number]) => {
			const table = $from.doc.nodeAt(start)!;
			table.forEach((row, rowOffset) =>
				row.forEach((cell, offset) => {
					const pos = start + 2 + rowOffset + offset;
					if (pos >= reached || pos + cell.nodeSize <= from || (onlyFirst && within && done))
						return;
					done = true;
					const lead = cell.firstChild!;
					const kept = lead.isTextblock
						? lead.copy(Fragment.empty)
						: cell.type.schema.nodes.paragraph!.create();
					const end = pos + cell.nodeSize - 1;
					if (!lead.isTextblock) tr.replaceWith(map(pos + 1), map(end), kept);
					else {
						tr.delete(map(pos + 1 + lead.nodeSize), map(end));
						tr.delete(map(pos + 2), map(pos + lead.nodeSize));
					}
				}),
			);
		};
		if (first) empty(first);
		if (!within) {
			// The text beside the tables, from paragraph to paragraph.
			const near = (pos: number, side: 1 | -1) =>
				TextSelection.near($from.doc.resolve(pos), side).head;
			const [start, end] = [first ? near(first[1], 1) : from, last ? near(last[0], -1) : to];
			if (start < end) tr.delete(map(start), map(end));
		}
		if (last) empty(last);
		const at = tr.doc.resolve(tr.mapping.slice(since).map(from, -1));
		tr.setSelection(TextSelection.near(at, first ? 1 : -1));
	}

	override replace(tr: Transaction, content = Slice.empty): void {
		this.clear(tr, content.size > 0);
		if (content.size) this.put(tr, content, () => tr.replaceSelection(content));
	}

	override replaceWith(tr: Transaction, node: Node): void {
		this.clear(tr, true);
		const content = new Slice(Fragment.from(node), 0, 0);
		this.put(tr, content, () => tr.replaceSelectionWith(node, false));
	}

	/** Puts tables into the cell that was cleared; other content goes the usual way (`replace`). */
	private put(tr: Transaction, content: Slice, replace: () => void): void {
		const { $from } = tr.selection;
		const inCell = $from.depth > 1 && $from.node(-1).type.name === 'tableCell';
		if (!inCell || !content.content.content.some(isTable)) return replace();
		const since = tr.steps.length;
		replaceInCell(tr, $from, $from.pos, content);
		// The cell was emptied, so that it may now end with the table: like in Word, a line follows.
		const cell = $from.before(-1);
		const { lastChild, nodeSize } = tr.doc.nodeAt(cell)!;
		if (lastChild && isTable(lastChild)) {
			const line = $from.parent.type.create({ ...$from.parent.attrs, id: '' });
			tr.insert(cell + nodeSize - 1, line);
		}
		const end = tr.doc.resolve(tr.mapping.slice(since).map($from.pos));
		tr.setSelection(TextSelection.near(end, end.parent.inlineContent ? 1 : -1));
	}
}

/** Makes every text selection that crosses the edge of a cell one that leaves the cells alone. */
export function cellTextSelectionPlugin(): Plugin {
	return new Plugin({
		appendTransaction(_transactions, _before, { selection, tr }) {
			if (!(selection instanceof TextSelection) || selection instanceof CellTextSelection)
				return null;
			const { $anchor, $head, $from, to } = selection;
			const cell = ($pos: ResolvedPos) => {
				let depth = $pos.depth;
				while (depth && $pos.node(depth).type.name !== 'tableCell') depth--;
				return depth && $pos.before(depth);
			};
			return selection.empty || $from.end() >= to || cell($anchor) === cell($head)
				? null
				: tr.setSelection(new CellTextSelection($anchor, $head));
		},
	});
}
