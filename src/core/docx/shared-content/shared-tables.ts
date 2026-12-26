// Rows and columns that several people add to one table, or take out of it, at the same time. A
// column is a cell in each row, so a row made meanwhile lacks its cell or has one too many. Whoever
// made the row puts that right once both changes are there: only they do, so it happens once. The
// widths of the columns are one value of the table, and are read from its cells again.
import type { Node } from 'prosemirror-model';
import { Plugin, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { RESTRUCTURE_TABLE_META, SHARED_TABLE_META } from '../ui/table-structure-guard';

/** What stands for a cell whatever is typed in it. */
const keyOf = (cell: Node): string =>
	String(cell.attrs.sourceCellKey || cell.firstChild?.attrs.id || '');
const isEmpty = (cell: Node): boolean =>
	cell.childCount === 1 && cell.firstChild!.isTextblock && !cell.firstChild!.childCount;

interface Known {
	/** The column of each cell, as a number that stays when columns come and go. */
	columns: Map<string, number>;
	next: number;
	/** The cells of the rows this person made or took out. */
	own: Set<string>;
	/** The rest of the table when those rows were last looked at. */
	seen: string;
}

const rowsOf = (table: Node) =>
	table.children.map((row, index) => ({
		row,
		index,
		cells: row.children.map((cell) => ({ cell, key: keyOf(cell) })),
	}));
type Row = ReturnType<typeof rowsOf>[number];

/** One change of a row: a cell like that of `like` before the cell at `index`, or that cell gone. */
type Change = { index: number; like?: Node; column?: number };

/** Keeps the tables of one session straight. It outlives the view, as the session does. */
export class SharedTables {
	private readonly tables = new Map<string, Known>();

	/** `canWrite`: whether this person may change the document. */
	plugin(newId: (view: EditorView) => () => string, canWrite: () => boolean): Plugin {
		let settle: (() => void) | undefined;
		return new Plugin({
			appendTransaction: (transactions, before, state) => {
				for (const tr of transactions) {
					const id: unknown = tr.getMeta(SHARED_TABLE_META);
					if (typeof id === 'string') this.changed(id, before.doc, state.doc);
				}
				if (this.tables.size && transactions.some((tr) => tr.docChanged)) settle?.();
				return null;
			},
			view: (view) => {
				let waiting = false;
				settle = () => {
					if (waiting) return;
					waiting = true;
					// Not within the change of somebody else, which goes to nobody.
					queueMicrotask(() => {
						waiting = false;
						if (view.isDestroyed || !canWrite()) return;
						const tr = this.settled(view.state.tr, newId(view));
						if (tr.docChanged)
							view.dispatch(
								tr.setMeta(RESTRUCTURE_TABLE_META, true).setMeta('addToHistory', false),
							);
					});
				};
				settle();
				return { destroy: () => (settle = undefined) };
			},
		});
	}

	/** Notes which columns the table has, and which of its rows are new, after an edit made here. */
	private changed(id: string, before: Node, after: Node): void {
		const [old, table] = [tableIn(before, id), tableIn(after, id)];
		if (!table || !old) return;
		let known = this.tables.get(id);
		if (!known)
			this.tables.set(id, (known = { columns: new Map(), next: 0, own: new Set(), seen: '' }));
		const [earlier, rows] = [rowsOf(old.node), rowsOf(table.node)];
		for (const version of [earlier, rows]) numberColumns(known, version);
		// A row taken out is this person's to put right too, once they undo that.
		for (const [some, others] of [
			[rows, earlier],
			[earlier, rows],
		] as const) {
			const keys = new Set(others.flatMap(({ cells }) => cells.map(({ key }) => key)));
			for (const { cells } of some)
				if (cells.every(({ key }) => !keys.has(key)))
					for (const { key } of cells) known.own.add(key);
		}
	}

	/** `tr` with what the tables changed here lack or have too much. */
	private settled(tr: Transaction, newId: () => string): Transaction {
		for (const [id, known] of this.tables) {
			const table = tableIn(tr.doc, id);
			if (!table) continue;
			this.settleRows(tr, known, table, newId);
			settleGrid(tr, table.pos);
		}
		return tr;
	}

	private settleRows(
		tr: Transaction,
		known: Known,
		{ node, pos }: { node: Node; pos: number },
		newId: () => string,
	): void {
		const rows = rowsOf(node);
		const isOwn = (row: Row) => row.cells.some(({ key }) => known.own.has(key));
		const count = (row: Row) => row.cells.filter(({ key }) => known.columns.has(key)).length;
		const model = rows
			.filter((row) => !isOwn(row) && count(row))
			.reduce<Row | undefined>(
				(best, row) => (best && count(best) >= count(row) ? best : row),
				undefined,
			);
		if (!model) return;
		const seen = JSON.stringify([
			rows.map((row) => isOwn(row) && row.cells.length),
			model.cells.map(({ key }) => key),
		]);
		if (seen === known.seen) return;
		known.seen = seen;
		for (const row of rows) {
			if (!isOwn(row)) continue;
			const changes = changesOf(row, model, known);
			if (row.cells.length + changes.reduce((sum, { like }) => sum + (like ? 1 : -1), 0) < 1)
				continue;
			for (const { index, like, column } of changes.reverse()) {
				// Whatever changed so far is behind the start of this table.
				const now = tr.doc.nodeAt(pos)!;
				let at = pos + 2;
				for (let before = 0; before < row.index; before++) at += now.child(before).nodeSize;
				const line = now.child(row.index);
				for (let before = 0; before < index; before++) at += line.child(before).nodeSize;
				if (!like) {
					tr.delete(at, at + line.child(index).nodeSize);
					continue;
				}
				const key = newId();
				known.own.add(key);
				known.columns.set(key, column!);
				tr.insert(at, blankLike(like, key));
			}
		}
	}
}

/** Gives each column of the full rows the number that one of its cells has, or a new one. */
function numberColumns(known: Known, rows: readonly Row[]): void {
	const width = Math.max(...rows.map(({ cells }) => cells.length));
	const full = rows.filter(({ cells }) => cells.length === width);
	for (let column = 0; column < width; column++) {
		const keys = full.map(({ cells }) => cells[column]!.key);
		const number = keys.map((key) => known.columns.get(key)).find((item) => item !== undefined);
		for (const key of keys) known.columns.set(key, number ?? known.next);
		if (number === undefined) known.next++;
	}
}

/** What makes `row` have the columns of `model`, first to last. */
function changesOf(row: Row, model: Row, known: Known): Change[] {
	const { columns } = known;
	const wanted = new Set(model.cells.map(({ key }) => columns.get(key)));
	const held = new Set(row.cells.map(({ key }) => columns.get(key)));
	const changes: Change[] = [];
	let at = 0;
	/** The cells of the row up to the next one of a column that both have. */
	const own = () => {
		const cells: { index: number; key: string; cell: Node }[] = [];
		for (; at < row.cells.length; at++) {
			const { key, cell } = row.cells[at]!;
			const column = columns.get(key);
			if (column !== undefined && wanted.has(column)) break;
			// A column that is gone; what was written in its cell stays.
			if (column !== undefined) {
				if (isEmpty(cell)) changes.push({ index: at });
			} else cells.push({ index: at, key, cell });
		}
		return cells;
	};
	let free = own();
	for (const { key, cell } of model.cells) {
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
		if (pair) columns.set(pair.key, number);
		else changes.push({ index: at, like: cell, column: number });
	}
	return changes.sort((a, b) => a.index - b.index);
}

function tableIn(doc: Node, id: string): { node: Node; pos: number } | undefined {
	let found: { node: Node; pos: number } | undefined;
	doc.descendants((node, pos) => {
		if (found || node.isTextblock) return false;
		if (node.type.name === 'table' && node.attrs.id === id) found = { node, pos };
		return !found;
	});
	return found;
}

/** An empty cell formatted like `cell`. */
function blankLike(cell: Node, id: string): Node {
	const first = cell.firstChild!;
	const paragraph = cell.type.schema.nodes.paragraph!;
	const { align, style, direction } = first.attrs;
	const attrs = first.type === paragraph ? { align, style, direction } : {};
	return cell.type.create(
		{ ...cell.attrs, sourceCellKey: id, contentControl: null },
		paragraph.create({ ...attrs, id }),
	);
}

/** Two people who change the columns of a table at once each say how wide all of them are. */
function settleGrid(tr: Transaction, pos: number): void {
	const table = tr.doc.nodeAt(pos);
	if (!table || typeof table.attrs.grid !== 'string') return;
	const plain = ({ attrs }: Node) => Number(attrs.colspan) === 1 && Number(attrs.rowspan) === 1;
	const width = table.firstChild?.childCount ?? 0;
	if (
		!width ||
		!table.children.every((row) => row.childCount === width && row.children.every(plain))
	)
		return;
	let grid: unknown;
	try {
		grid = JSON.parse(table.attrs.grid);
	} catch {
		return;
	}
	if (!Array.isArray(grid) || grid.length === width) return;
	const known = grid.filter((item): item is number => Number.isSafeInteger(item) && item > 0);
	const usual =
		Math.round(known.reduce((sum, item) => sum + item, 0) / (known.length || 1)) || 1440;
	const widths = table.firstChild!.children.map(({ attrs }) =>
		Number.isSafeInteger(attrs.widthTwips) && attrs.widthTwips > 0 ? attrs.widthTwips : usual,
	);
	tr.setNodeAttribute(pos, 'grid', JSON.stringify(widths));
}
