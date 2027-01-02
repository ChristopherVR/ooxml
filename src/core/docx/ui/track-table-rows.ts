// Word's tracked row insertions and deletions (`w:trPr/w:ins`, `w:del`) for a table edit made
// while tracking, as Word 16 records them: an inserted row and its cells' paragraph marks are
// marked inserted; a deleted row stays, with its row, paragraph marks and text marked deleted (a
// row the same edit inserted earlier goes for good). An inserted column is one "Formatted Table"
// change that rejecting leaves in place; other structure edits (deleting a column, merging and
// splitting cells) are not tracked. In a shared document rows and cells come and go one by one, and
// are recorded the same.
import { Fragment, Slice, type Node } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { ReplaceStep, type Step } from 'prosemirror-transform';
import type { Revision } from '../model';
import { parseJson } from './parse-json';
import {
	tablePriorAttributes,
	tablePropertyRevisionOf,
	type TablePropertyRevision,
} from './table-property-revision';
import { keysOf, removeTableRow, slotsOf } from './table-slots';
import { RESTRUCTURE_TABLE_META } from './table-structure-guard';

type RowKind = 'insert' | 'delete';

/** The tracked insertion or deletion of a table row node. */
export function rowRevisionOf(row: Node): Revision | undefined {
	if (row.type.name !== 'tableRow') return undefined;
	const revision = (row.attrs.properties as { revision?: Revision } | null)?.revision;
	return revision?.kind === 'insert' || revision?.kind === 'delete' ? revision : undefined;
}

const paragraphIds = (node: Node): Set<string> => {
	const ids = new Set<string>();
	node.descendants((child) => {
		if (child.type.name === 'paragraph' && child.attrs.id) ids.add(String(child.attrs.id));
		return child.type.name !== 'paragraph';
	});
	return ids;
};
/** With the names of the cells that merged cells in `node` run through. */
const namesIn = (node: Node): Set<string> => {
	const names = paragraphIds(node);
	node.descendants((child) => {
		if (child.type.name === 'tableCell') for (const key of keysOf(child)) names.add(key);
		return child.type.name !== 'paragraph';
	});
	return names;
};
/**
 * The rows of `table` that `other`, the same table before or after the edit, lacks. A row that only
 * continues merged cells has no paragraph: it goes by the names of those cells, where rows came or
 * went (merging cells gives such rows new names).
 */
function rowsMissingIn(other: Node, table: Node, ids: ReadonlySet<string>): Node[] {
	const names = other.childCount === table.childCount ? undefined : namesIn(other);
	const slots = names && slotsOf(table);
	return table.children.filter((row, index) => {
		const own = [...paragraphIds(row)];
		if (row.childCount) return own.length > 0 && own.every((id) => !ids.has(id));
		const keys = slots?.[index]?.map(({ key }) => key) ?? [];
		return keys.length > 0 && keys.every((key) => !names!.has(key));
	});
}
const gridLength = (table: Node) => {
	const grid = parseJson(table.attrs.grid);
	return Array.isArray(grid) ? grid.length : 0;
};

interface Marker {
	author: string;
	date: string;
	nextId: () => string;
}

/** `row` marked inserted or deleted: the row, its cells' paragraph marks and (deleted) text. */
function markRow(row: Node, kind: RowKind, { author, date, nextId }: Marker): Node {
	const revision = (): Revision => ({ id: nextId(), kind, author, date });
	const { deletion } = row.type.schema.marks;
	const markBlock = (node: Node): Node => {
		if (node.type.name === 'tableCell')
			return node.type.create(node.attrs, node.children.map(markBlock), node.marks);
		if (node.type.name !== 'paragraph') return node;
		const content = node.children.map((child) =>
			kind === 'delete' && deletion && !deletion.isInSet(child.marks)
				? child.mark(deletion.create({ id: nextId(), author, date }).addToSet(child.marks))
				: child,
		);
		const own = node.attrs.markRevision as Revision | null;
		return node.type.create(
			{ ...node.attrs, markRevision: own ?? revision() },
			content,
			node.marks,
		);
	};
	const cells = row.children.map(markBlock);
	const properties = { ...(row.attrs.properties as object | null), revision: revision() };
	return row.type.create({ ...row.attrs, properties }, cells, row.marks);
}

/** `slice` with the rows of the tables it brings whole marked inserted, as Word records a new table. */
export function withInsertedRows(slice: Slice, marker: Marker): Slice {
	const { content, openStart, openEnd } = slice;
	const blocks = content.content.map((node, index) =>
		node.type.name !== 'table' ||
		(index === 0 && openStart > 0) ||
		(index === content.childCount - 1 && openEnd > 0)
			? node
			: node.copy(Fragment.from(node.children.map((row) => markRow(row, 'insert', marker)))),
	);
	return new Slice(Fragment.from(blocks), openStart, openEnd);
}

/** What a deleted `row` leaves: itself, marked deleted, or nothing when it was a tracked insertion. */
function deletedRow(row: Node, marker: Marker): Node[] {
	const kind = rowRevisionOf(row)?.kind;
	return kind === 'insert' ? [] : [kind === 'delete' ? row : markRow(row, 'delete', marker)];
}

/** The documents before and after an edit, and who made it. */
interface Edit {
	oldState: EditorState;
	newState: EditorState;
	marker: Marker;
}

/** `rows`, or a whole table, in place of what the edit left from `from` to `to`. */
const withRows = ({ newState }: Edit, from: number, to: number, rows: Node | readonly Node[]) =>
	newState.tr.replaceWith(from, to, rows).setMeta(RESTRUCTURE_TABLE_META, true);

/**
 * Word records an inserted column as the table's "Formatted Table" change, which rejecting leaves in
 * place: its snapshot is the table as it is now.
 */
function withColumn({ newState, marker }: Edit, pos: number, before: Node): Transaction {
	const { author, date, nextId } = marker;
	return newState.tr
		.setNodeAttribute(pos, 'propertyRevision', {
			...(tablePropertyRevisionOf(before) ?? { id: nextId(), author, date }),
			prior: tablePriorAttributes(newState.doc.nodeAt(pos)!),
		} satisfies TablePropertyRevision)
		.setMeta(RESTRUCTURE_TABLE_META, true);
}

/**
 * The tracked version of rows or cells that were put in or taken out by themselves, as while others
 * edit the table too: undefined when the steps are something else.
 */
function trackTableParts(
	{ from, to, slice }: ReplaceStep,
	single: boolean,
	edit: Edit,
): Transaction | 'untracked' | undefined {
	const { doc } = edit.oldState;
	const removed = doc.slice(from, to);
	if (removed.openStart || removed.openEnd || (slice.size && removed.size)) return undefined;
	const { content } = slice.size ? slice : removed;
	const kind = content.firstChild?.type.name;
	if (kind === 'tableRow' && single) {
		const rows = content.content.flatMap((row) =>
			slice.size ? markRow(row, 'insert', edit.marker) : deletedRow(row, edit.marker),
		);
		return rows.length ? withRows(edit, from, from + slice.size, rows) : 'untracked';
	}
	if (kind !== 'tableCell') return undefined;
	const place = doc.resolve(from);
	const before = place.node(-1);
	const pos = place.before(-1);
	return slice.size && edit.newState.doc.nodeAt(pos)?.type === before.type
		? withColumn(edit, pos, before)
		: 'untracked';
}

/**
 * The tracked version of a transaction that replaced one table, or added rows or cells to one or took
 * them out (`steps`): a transaction to append, `'untracked'` for a structure edit Word does not
 * track, or undefined when `steps` are not a table edit.
 */
export function trackTableStructure(
	steps: readonly Step[],
	oldState: EditorState,
	newState: EditorState,
	author: string,
	date: string,
	nextId: () => string,
): Transaction | 'untracked' | undefined {
	const [step] = steps;
	if (!(step instanceof ReplaceStep) || step.slice.openStart || step.slice.openEnd)
		return undefined;
	const marker: Marker = { author, date, nextId };
	const edit: Edit = { oldState, newState, marker };
	const single = steps.length === 1;
	const parts = trackTableParts(step, single, edit);
	if (parts || !single) return parts;
	const { from, to } = step;
	const { content } = step.slice;
	const before = oldState.doc.nodeAt(from);
	const after = content.firstChild;
	const isTable = after?.type.name === 'table';
	if (
		before?.type.name !== 'table' ||
		from + before.nodeSize !== to ||
		content.childCount !== 1 ||
		!after ||
		(!isTable && after.type.name !== 'paragraph')
	)
		return undefined;
	// A deleted row can leave the rest of its merged cells to the next one, which is not new then.
	const inserted = new Set(isTable ? rowsMissingIn(before, after, namesIn(before)) : []);
	const deleted = new Set(
		isTable ? rowsMissingIn(after, before, paragraphIds(after)) : before.children,
	);
	const end = from + after.nodeSize;
	if (inserted.size && !deleted.size) {
		const rows = after.children.map((row) =>
			inserted.has(row) ? markRow(row, 'insert', marker) : row,
		);
		return withRows(edit, from, end, after.copy(Fragment.from(rows)));
	}
	if (deleted.size && !inserted.size) {
		const isOwn = (row: Node) => deleted.has(row) && rowRevisionOf(row)?.kind === 'insert';
		const own = before.children.flatMap((row, index) => (isOwn(row) ? index : []));
		// Rows that were all tracked insertions go for good, and the table with them.
		if (own.length === deleted.size) return 'untracked';
		const rows = before.children.flatMap((row) =>
			deleted.has(row) && !isOwn(row) ? deletedRow(row, marker) : row,
		);
		const tr = withRows(edit, from, end, before.copy(Fragment.from(rows)));
		for (const index of own.reverse())
			removeTableRow(tr, tr.doc.resolve(from + 1).posAtIndex(index));
		return tr;
	}
	return isTable && gridLength(after) > gridLength(before)
		? withColumn(edit, from, before)
		: 'untracked';
}
