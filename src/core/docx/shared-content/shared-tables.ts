// Rows and columns that several people add to one table, or take out of it, at the same time. A
// column is a cell in each row, so a row made meanwhile lacks its cell or has one too many. In a
// room the cells of a new row name their columns. In a step session its author repairs it. The
// widths of the columns are one value of the table, and are read from its cells again.
import type { Node } from 'prosemirror-model';
import { Plugin, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { isEmpty, plain, columnSource, columnChanges, type Change } from './table-columns';
import { cellKeyOf as keyOf } from '../ui/table-slots';
import { parseJson } from '../ui/parse-json';
import { RESTRUCTURE_TABLE_META, SHARED_TABLE_META } from '../ui/table-structure-guard';
import { UNRECORDED_META } from '../ui/unrecorded-meta';

interface Known {
	/** The column of each cell, as a number that stays when columns come and go. */
	columns: Map<string, number>;
	next: number;
	/** The cells of the rows this person made or took out. */
	own: Set<string>;
	/** The last grid before a local column edit, indexed by stable column number. */
	widths?: Map<number, number>;
}

/** Keeps the tables of one session straight. It outlives the view, as the session does. */
export class SharedTables {
	private readonly tables = new Map<string, Known>();
	private readonly reconciled = new WeakSet<Node>();

	/** `canWrite`: whether this person may change the document. */
	plugin(newId: (view: EditorView) => () => string, canWrite: () => boolean): Plugin {
		let settle: (() => void) | undefined;
		return new Plugin({
			appendTransaction: (transactions, before, state) => {
				for (const tr of transactions) {
					const id: unknown = tr.getMeta(SHARED_TABLE_META);
					if (typeof id === 'string') this.changed(id, before.doc, state.doc);
				}
				if (transactions.some((tr) => tr.docChanged || tr.getMeta('word-yjs-status'))) settle?.();
				return null;
			},
			view: (view) => {
				settle = () =>
					// Not within the change of somebody else, which goes to nobody.
					queueMicrotask(() => {
						if (view.isDestroyed || !canWrite()) return;
						let ids: (() => string) | undefined;
						const tr = this.settled(view.state.tr, () => (ids ??= newId(view))());
						if (tr.docChanged)
							view.dispatch(
								tr
									.setMeta(RESTRUCTURE_TABLE_META, true)
									.setMeta(UNRECORDED_META, true)
									.setMeta('addToHistory', false),
							);
					});
				settle();
				return { destroy: () => (settle = undefined) };
			},
		});
	}

	/** Notes which columns the table has, and which of its rows are new, after an edit made here. */
	private changed(id: string, before: Node, after: Node): void {
		const match = (node: Node) => node.type.name === 'table' && node.attrs.id === id;
		const old = before.children.find(match),
			table = after.children.find(match);
		if (!table || !old) return;
		let known = this.tables.get(id);
		if (!known) this.tables.set(id, (known = { columns: new Map(), next: 0, own: new Set() }));
		const [earlier, rows] = [old.children, table.children];
		for (const version of [earlier, rows]) numberColumns(known, version);
		if (old.attrs.grid !== table.attrs.grid) {
			const grid = parseJson(old.attrs.grid);
			const first = old.firstChild;
			if (first && Array.isArray(grid) && first.childCount === grid.length) {
				const widths = new Map<number, number>();
				for (const [index, cell] of first.children.entries()) {
					const column = known.columns.get(keyOf(cell));
					if (column !== undefined && isWidth(grid[index])) widths.set(column, grid[index]);
				}
				known.widths = widths;
			}
		}
		// A row taken out is this person's to put right too, once they undo that.
		for (const [some, others] of [
			[rows, earlier],
			[earlier, rows],
		] as const) {
			const keys = new Set(others.flatMap((row) => row.children.map(keyOf)));
			for (const row of some)
				if (row.children.every((cell) => !keys.has(keyOf(cell))))
					for (const cell of row.children) known.own.add(keyOf(cell));
		}
	}

	/** Even a fresh editor can repair a marked row without a local edit of the table. */
	private settled(tr: Transaction, newId: () => string): Transaction {
		tr.doc.forEach((node, offset) => {
			if (node.type.name !== 'table' || this.reconciled.has(node)) return;
			const known = this.tables.get(node.attrs.id);
			const source = columnSource(node);
			const count = tr.steps.length;
			if (known || source) {
				const pos = tr.mapping.map(offset);
				const rows = node.children;
				const model = known && modelRow(rows, known);
				for (const [index, row] of rows.entries()) {
					if (row.firstChild?.attrs.sharedColumn) {
						if (source) applyChanges(tr, pos, index, row, columnChanges(row, source), newId);
					} else if (known && model && isOwn(row, known)) {
						applyChanges(tr, pos, index, row, changesOf(row, model, known), newId, known);
					}
				}
				settleGrid(tr, pos, known);
			}
			if (tr.steps.length === count) this.reconciled.add(node);
		});
		return tr;
	}
}

const isOwn = (row: Node, known: Known) => row.children.some((cell) => known.own.has(keyOf(cell)));

function modelRow(rows: readonly Node[], known: Known) {
	const count = (row: Node) => row.children.filter((cell) => known.columns.has(keyOf(cell))).length;
	return rows
		.filter((row) => !isOwn(row, known) && count(row))
		.sort((a, b) => count(b) - count(a))[0];
}

function applyChanges(
	tr: Transaction,
	pos: number,
	rowIndex: number,
	row: Node,
	changes: Change[],
	newId: () => string,
	known?: Known,
) {
	if (changes.length >= row.childCount && changes.every((change) => !change.like)) return;
	for (const { index, like, column } of changes.sort((a, b) => a.index - b.index).reverse()) {
		const start = tr.doc.resolve(pos + 1).posAtIndex(rowIndex);
		const at = tr.doc.resolve(start + 1).posAtIndex(index);
		if (!like) {
			tr.delete(at, at + row.child(index).nodeSize);
			continue;
		}
		const key = newId();
		known?.own.add(key);
		known?.columns.set(key, column!);
		tr.insert(at, blankLike(like, key, known ? null : keyOf(like)));
	}
}

/** Gives each column of the full rows the number that one of its cells has, or a new one. */
function numberColumns(known: Known, rows: readonly Node[]): void {
	const width = Math.max(...rows.map((row) => row.childCount));
	const full = rows.filter((row) => row.childCount === width);
	for (let column = 0; column < width; column++) {
		const keys = full.map((row) => keyOf(row.child(column)));
		const number = keys.map((key) => known.columns.get(key)).find((item) => item !== undefined);
		for (const key of keys) known.columns.set(key, number ?? known.next);
		if (number === undefined) known.next++;
	}
}

/** What makes `row` have the columns of `model`, first to last. */
function changesOf(row: Node, model: Node, known: Known): Change[] {
	const { columns } = known;
	const wanted = new Set(model.children.map((cell) => columns.get(keyOf(cell))));
	const held = new Set(row.children.map((cell) => columns.get(keyOf(cell))));
	const changes: Change[] = [];
	let at = 0;
	/** The cells of the row up to the next one of a column that both have. */
	const own = () => {
		const cells: string[] = [];
		for (; at < row.childCount; at++) {
			const cell = row.child(at),
				key = keyOf(cell);
			const column = columns.get(key);
			if (column !== undefined && wanted.has(column)) break;
			// A column that is gone; what was written in its cell stays.
			if (column !== undefined) {
				if (isEmpty(cell)) changes.push({ index: at });
			} else cells.push(key);
		}
		return cells;
	};
	let free = own();
	for (const cell of model.children) {
		const key = keyOf(cell);
		const column = columns.get(key);
		if (column !== undefined && held.has(column)) {
			at++;
			free = own();
			continue;
		}
		const number = column ?? known.next++;
		columns.set(key, number);
		// Somebody who had the row already added the column to it as well.
		const pair = free.shift();
		if (pair) columns.set(pair, number);
		else changes.push({ index: at, like: cell, column: number });
	}
	return changes;
}

/** An empty cell formatted like `cell`. */
function blankLike(cell: Node, id: string, sharedColumn: string | null): Node {
	const first = cell.firstChild!;
	const paragraph = cell.type.schema.nodes.paragraph!;
	const { align, style, direction } = first.attrs;

	return cell.type.create(
		{ ...cell.attrs, sourceCellKey: id, sharedColumn, contentControl: null },
		paragraph.create({ align, style, direction, id }),
	);
}

const isWidth = (item: unknown): item is number => Number.isSafeInteger(item) && Number(item) > 0;

/** Two people who change the columns of a table at once each say how wide all of them are. */
function settleGrid(tr: Transaction, pos: number, known?: Known): void {
	const table = tr.doc.nodeAt(pos);
	if (!table) return;
	const width = table.firstChild?.childCount ?? 0;
	if (!width || !table.children.every((row) => row.childCount === width && plain(row))) return;
	// Undoing competing writes to the grid can clear the attribute altogether.
	// Rebuild from the surviving cells only if the table used to have a grid.
	const grid = known?.widths && table.attrs.grid == null ? [] : parseJson(table.attrs.grid);
	if (!Array.isArray(grid) || grid.length === width) return;
	const usual = grid.find(isWidth) ?? 1440;
	const widths = table.firstChild!.children.map((cell) => {
		if (isWidth(cell.attrs.widthTwips)) return cell.attrs.widthTwips;
		const column = known?.columns.get(keyOf(cell));
		return column === undefined ? usual : (known?.widths?.get(column) ?? usual);
	});
	tr.setNodeAttribute(pos, 'grid', JSON.stringify(widths));
}
