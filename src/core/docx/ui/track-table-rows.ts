// Word's tracked row insertions and deletions (`w:trPr/w:ins`, `w:del`) for a table edit made
// while tracking, as Word 16 records them: an inserted row and its cells' paragraph marks are
// marked inserted; a deleted row stays, with its row, paragraph marks and text marked deleted (a
// row the same edit inserted earlier goes for good). An inserted column is one "Formatted Table"
// change that rejecting leaves in place; other structure edits (deleting a column, merging and
// splitting cells) are not tracked.
import { Fragment, type Node } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { ReplaceStep, type Step } from 'prosemirror-transform';
import type { Revision } from '../model';
import {
	tablePriorAttributes,
	tablePropertyRevisionOf,
	type TablePropertyRevision,
} from './table-property-revision';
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
const disjoint = (row: Node, ids: ReadonlySet<string>) => {
	const own = paragraphIds(row);
	return own.size > 0 && [...own].every((id) => !ids.has(id));
};
const gridLength = (table: Node) => {
	try {
		return (JSON.parse(String(table.attrs.grid ?? '[]')) as unknown[]).length;
	} catch {
		return 0;
	}
};

interface Marker {
	author: string;
	date: string;
	nextId: () => string;
}

/** `row` marked inserted or deleted: the row, its cells' paragraph marks and (deleted) text. */
function markRow(row: Node, kind: RowKind, { author, date, nextId }: Marker): Node {
	const revision = (): Revision => ({ id: nextId(), kind, author, date });
	const schema = row.type.schema;
	const deletion = schema.marks.deletion;
	const markBlock = (node: Node): Node => {
		if (node.type.name === 'paragraph') {
			const content: Node[] = [];
			node.forEach((child) => {
				const already = child.marks.some((mark) => mark.type.name === 'deletion');
				content.push(
					kind === 'delete' && deletion && !already
						? child.mark(deletion.create({ id: nextId(), author, date }).addToSet(child.marks))
						: child,
				);
			});
			const own = node.attrs.markRevision as Revision | null;
			return node.type.create(
				{ ...node.attrs, markRevision: own ?? revision() },
				Fragment.fromArray(content),
				node.marks,
			);
		}
		if (node.type.name === 'tableCell') {
			const content: Node[] = [];
			node.forEach((child) => content.push(markBlock(child)));
			return node.type.create(node.attrs, Fragment.fromArray(content), node.marks);
		}
		return node;
	};
	const cells: Node[] = [];
	row.forEach((cell) => cells.push(markBlock(cell)));
	const properties = { ...((row.attrs.properties as Record<string, unknown> | null) ?? {}) };
	properties.revision = revision();
	return row.type.create({ ...row.attrs, properties }, Fragment.fromArray(cells), row.marks);
}

/** `before` with the rows `after` no longer has marked deleted (inserted ones dropped). */
function withDeletedRows(before: Node, deleted: ReadonlySet<Node>, marker: Marker): Node | null {
	const rows: Node[] = [];
	before.forEach((row) => {
		if (!deleted.has(row)) rows.push(row);
		else if (rowRevisionOf(row)?.kind === 'insert') return;
		else rows.push(rowRevisionOf(row)?.kind === 'delete' ? row : markRow(row, 'delete', marker));
	});
	return rows.length ? before.copy(Fragment.fromArray(rows)) : null;
}

/**
 * The tracked version of a transaction that replaced one table or added rows (`steps`): a transaction to append,
 * `'untracked'` for a structure edit Word does not track, or undefined when `steps` are not a
 * table edit.
 */
export function trackTableStructure(
	steps: readonly Step[],
	oldState: EditorState,
	newState: EditorState,
	author: string,
	date: string,
	nextId: () => string,
): Transaction | 'untracked' | undefined {
	if (steps.length !== 1 || !(steps[0] instanceof ReplaceStep)) return undefined;
	const step = steps[0];
	const { content, openStart, openEnd } = step.slice;
	const marker: Marker = { author, date, nextId };
	// Rows added on their own, as while others edit the table too.
	if (step.from === step.to && !openStart && content.firstChild?.type.name === 'tableRow') {
		const rows: Node[] = [];
		content.forEach((row) => rows.push(markRow(row, 'insert', marker)));
		return newState.tr
			.replaceWith(step.from, step.from + content.size, rows)
			.setMeta(RESTRUCTURE_TABLE_META, true);
	}
	const before = oldState.doc.nodeAt(step.from);
	const after = content.childCount === 1 ? content.firstChild : null;
	if (
		before?.type.name !== 'table' ||
		step.from + before.nodeSize !== step.to ||
		openStart ||
		openEnd ||
		!after ||
		(after.type.name !== 'table' && after.type.name !== 'paragraph')
	)
		return undefined;
	const oldIds = paragraphIds(before);
	const newIds = paragraphIds(after);
	const inserted: Node[] = [];
	if (after.type.name === 'table')
		after.forEach((row) => disjoint(row, oldIds) && inserted.push(row));
	const deleted = new Set<Node>();
	before.forEach((row) => {
		if (after.type.name !== 'table' || disjoint(row, newIds)) deleted.add(row);
	});
	let replacement: Node | null | undefined;
	if (inserted.length && !deleted.size && after.type.name === 'table') {
		const rows: Node[] = [];
		after.forEach((row) =>
			rows.push(inserted.includes(row) ? markRow(row, 'insert', marker) : row),
		);
		replacement = after.copy(Fragment.fromArray(rows));
	} else if (deleted.size && !inserted.length) {
		replacement = withDeletedRows(before, deleted, marker);
		// Rows that were all tracked insertions go for good, and the table with them.
		if (!replacement) return 'untracked';
	} else if (after.type.name === 'table' && gridLength(after) > gridLength(before)) {
		// Word records an inserted column as the table's "Formatted Table" change, which rejecting
		// leaves in place: its snapshot is the table as it is now.
		const existing = tablePropertyRevisionOf(before);
		const revision: TablePropertyRevision = {
			id: existing?.id ?? nextId(),
			author: existing?.author ?? author,
			date: existing?.date ?? date,
			...(existing?.source ? { source: existing.source } : {}),
			prior: tablePriorAttributes(after),
		};
		replacement = after.type.create(
			{ ...after.attrs, propertyRevision: revision },
			after.content,
			after.marks,
		);
	} else return 'untracked';
	const tr = newState.tr.replaceWith(step.from, step.from + after.nodeSize, replacement);
	return tr.setMeta(RESTRUCTURE_TABLE_META, true);
}
