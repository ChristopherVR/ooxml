// Tracked row insertions and deletions as review ranges: like Word's one revision per row, a row
// range takes in the changes of the same kind inside the row (its cells' paragraph marks and, for
// a deletion, its text), and resolving it keeps or removes the row whole.
import type { Node } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import type { Revision } from '../model';
import { clearInlineTextRevisions, restoreRunInsertions } from './review-inline-revisions';
import { removeTableRow } from './table-slots';
import { endsSection } from './track-paragraph-marks';
import { rowRevisionOf } from './track-table-rows';

export interface RowRange {
	id: string;
	kind: 'insert' | 'delete';
	author: string;
	from: number;
	to: number;
	/** The row, mapped before resolving. */
	rowPos: number;
}

/** The tracked rows of `doc`, in document order. */
export function rowRevisionRanges(doc: Node): RowRange[] {
	const ranges: RowRange[] = [];
	doc.descendants((node, pos) => {
		const revision = rowRevisionOf(node);
		if (revision)
			ranges.push({
				id: revision.id,
				kind: revision.kind as 'insert' | 'delete',
				author: revision.author,
				from: pos + 1,
				to: pos + node.nodeSize - 1,
				rowPos: pos,
			});
		return node.type.name !== 'paragraph';
	});
	return ranges;
}

/** The kind of change a range inside a row stands for (`paragraphMark` by its paragraph's mark). */
type Inner = { kind: string; from: number; author: string; paragraphPos?: number };
function innerKind(doc: Node, range: Inner): string {
	if (range.kind !== 'paragraphMark' || range.paragraphPos === undefined) return range.kind;
	const mark = doc.nodeAt(range.paragraphPos)?.attrs.markRevision as Revision | null | undefined;
	return mark?.kind ?? range.kind;
}

/**
 * `ranges` with each tracked row in place of the changes of its kind and author inside it, placed
 * before the first change at or after the row's start.
 */
export function withRowRanges<T extends Inner>(
	doc: Node,
	ranges: T[],
	rows: readonly RowRange[],
	toRange: (row: RowRange) => T,
): T[] {
	if (!rows.length) return ranges;
	const result = ranges.filter(
		(range) =>
			!rows.some(
				(row) =>
					range.from >= row.from &&
					range.from <= row.to &&
					range.author === row.author &&
					innerKind(doc, range) === row.kind,
			),
	);
	for (const row of rows) {
		const at = result.findIndex((range) => range.from >= row.from);
		result.splice(at < 0 ? result.length : at, 0, toRange(row));
	}
	return result;
}

/**
 * The ranges that are one change with `range`: a table whose rows one reviewer inserted into a
 * paragraph, and the paragraph mark that breaks the paragraph before it. Word lists them as one
 * revision; resolved apart, rejecting them would leave the paragraph divided.
 */
export function splitTableRanges<T extends Inner & { rowPos?: number }>(
	doc: Node,
	ranges: readonly T[],
	range: T,
): T[] {
	let tablePos: number;
	if (range.rowPos !== undefined) tablePos = doc.resolve(range.rowPos).before();
	else if (range.kind === 'paragraphMark' && range.paragraphPos !== undefined)
		tablePos = range.paragraphPos + (doc.nodeAt(range.paragraphPos)?.nodeSize ?? 0);
	else return [];
	const { nodeBefore: paragraph, nodeAfter: table } = doc.resolve(tablePos);
	const mark = paragraph?.attrs.markRevision as Revision | null | undefined;
	if (table?.type.name !== 'table' || mark?.kind !== 'insert') return [];
	// Without a paragraph after the table, or across a section break, there is nothing to join.
	const following = doc.resolve(tablePos + table.nodeSize).nodeAfter;
	if (following?.type !== paragraph!.type || endsSection(doc, paragraph!)) return [];
	const whole = table.children.every((row) => {
		const revision = rowRevisionOf(row);
		return revision?.kind === 'insert' && revision.author === mark.author;
	});
	if (!whole) return [];
	const end = tablePos + table.nodeSize;
	const paragraphPos = tablePos - paragraph!.nodeSize;
	return ranges.filter(
		(item) =>
			(item.kind === 'paragraphMark' && item.paragraphPos === paragraphPos) ||
			(item.rowPos !== undefined &&
				item.rowPos > tablePos &&
				item.rowPos < end &&
				doc.resolve(item.rowPos).before() === tablePos),
	);
}

/** Clears a paragraph mark's change; a mark inserted and then deleted is the insertion again. */
function restoreMark(tr: Transaction, node: Node, pos: number): void {
	const insertion = node.type.spec.attrs?.markInsertion ? node.attrs.markInsertion : null;
	tr.setNodeAttribute(pos, 'markRevision', insertion ?? null);
	if (insertion) tr.setNodeAttribute(pos, 'markInsertion', null);
}

/** Keeps or removes the tracked rows `ranges`, from the end of the document. */
export function resolveRowRanges(
	tr: Transaction,
	ranges: readonly { kind: string; rowPos?: number }[],
	mode: 'accept' | 'reject',
	/** Where a position of `ranges` is in `tr` now; they are those before `tr` by default. */
	current: (pos: number) => number = (pos) => tr.mapping.map(pos, 1),
): void {
	for (const range of [...ranges].sort((a, b) => (b.rowPos ?? 0) - (a.rowPos ?? 0))) {
		const pos = current(range.rowPos ?? 0);
		const row = tr.doc.nodeAt(pos);
		const revision = row && rowRevisionOf(row);
		if (!row || !revision) continue;
		if ((revision.kind === 'delete') === (mode === 'accept')) {
			const $row = tr.doc.resolve(pos);
			const table = $row.parent;
			// The table's last row takes the table along.
			if (table.childCount === 1) tr.delete($row.before(), $row.after());
			else removeTableRow(tr, pos);
			continue;
		}
		const markType = row.type.schema.marks[revision.kind === 'insert' ? 'insertion' : 'deletion'];
		const end = pos + row.nodeSize;
		// Only the changes the row stands for (its kind and author) are kept with it; another
		// reviewer's change inside the row stays pending.
		const own = (author: unknown) => author === revision.author;
		if (markType)
			tr.doc.nodesBetween(pos, end, (node, at) => {
				const mark = markType.isInSet(node.marks);
				if (node.isInline && mark && own(mark.attrs.author))
					tr.removeMark(at, at + node.nodeSize, mark);
			});
		clearInlineTextRevisions(tr, pos, end, revision.author);
		if (revision.kind === 'delete') restoreRunInsertions(tr, pos, end);
		tr.doc.nodesBetween(pos, end, (node, at) => {
			const mark = node.attrs.markRevision as Revision | null | undefined;
			if (node.type.name === 'paragraph' && mark?.kind === revision.kind && own(mark.author))
				restoreMark(tr, node, at);
			return node.type.name !== 'paragraph';
		});
		const {
			revision: _revision,
			insertion,
			...rest
		} = (row.attrs.properties ?? {}) as Record<string, unknown>;
		// A row inserted and then deleted is left as the insertion when its deletion is rejected.
		if (insertion) rest.revision = insertion;
		tr.setNodeAttribute(pos, 'properties', Object.keys(rest).length ? rest : null);
	}
}
