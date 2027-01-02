import { TextSelection, type Transaction } from 'prosemirror-state';
import type { Revision } from '../model';
import type { RevisionFilter } from '../revision-commands';
import type { EditorView } from 'prosemirror-view';
import type { Node } from 'prosemirror-model';
import { dispatchIsolatedCommand } from './command-history';
import { inlineNodeRun } from './run-adapter';
import {
	inlineTextRevision,
	clearInlineTextRevisions,
	restoreRunInsertions,
} from './review-inline-revisions';
import { settlePendingControls } from './pending-controls';
import { trackChangesPluginKey } from './track-changes-mode';
import { emptySimpleFieldResult } from './simple-field-input';
import { hasNoteRevisions, resolveNoteRevisions } from './note-parts';
import { paragraphMarkRevision, resolveParagraphMarkRange } from './review-paragraph-marks';
import { hasSectionPartRevisions, resolveSectionPartRevisions } from './review-section-parts';
import { formattingRevision, resolveFormattingRange } from './review-formatting';
import { resolveSectionRevisions, sectionRevisionRanges } from './review-section-properties';
import {
	resolveTablePropertyRevision,
	tablesWithPropertyRevisions,
	tableRevisionResolver,
} from './table-property-revision';
import { cellMarkOf, cellMarkRanges, resolveCellMarks } from './table-cell-marks';
import { RESTRUCTURE_TABLE_META } from './table-structure-guard';
import {
	resolveRowRanges,
	rowRevisionRanges,
	splitTableRanges,
	withRowRanges,
} from './review-table-rows';
import {
	paragraphFormattingRevision,
	resolveParagraphFormatting,
} from './review-paragraph-formatting';

export interface RevisionRange {
	id: string;
	kind:
		| 'insert'
		| 'delete'
		| 'formatChange'
		| 'paragraphChange'
		| 'numberingChange'
		| 'paragraphMark'
		| 'sectionChange'
		| 'tableChange'
		| 'cellInsert'
		| 'cellDelete'
		| 'cellMerge';
	/** The table of a "Formatted Table" change, mapped before applying a command. */
	tablePos?: number;
	/** A tracked row insertion or deletion: the row, mapped before applying a command. */
	rowPos?: number;
	/** Node position for a paragraph-format change, mapped before applying a command. */
	paragraphPos?: number;
	from: number;
	to: number;
	author: string;
	/** The move this range is one side of; both sides are accepted or rejected together. */
	move?: string;
}

// Selection changes retain the immutable document. Do not reconstruct every run just to
// refresh the review buttons, and let old documents leave the cache when history releases them.
const reviewQueries = new WeakMap<Node, { ranges: RevisionRange[]; anyChange?: boolean }>();

function reviewQuery(doc: Node) {
	let cached = reviewQueries.get(doc);
	if (!cached) {
		cached = { ranges: collectRevisionRanges(doc) };
		reviewQueries.set(doc, cached);
	}
	return cached;
}

// Each top-level block's ranges, relative to its start: an edit replaces one block and shares the
// rest, so the ranges of a long document are collected again only where it changed.
const blockRanges = new WeakMap<Node, readonly RevisionRange[]>();

/** Merges adjacent inline nodes sharing the same revision identity into one range. */
export function collectRevisionRanges(doc: import('prosemirror-model').Node): RevisionRange[] {
	const ranges: RevisionRange[] = [];
	doc.forEach((block, offset) => {
		let local = blockRanges.get(block);
		if (!local) {
			local = collectBlockRanges(block);
			blockRanges.set(block, local);
		}
		for (const range of local)
			ranges.push({
				...range,
				from: range.from + offset,
				to: range.to + offset,
				...(range.paragraphPos === undefined ? {} : { paragraphPos: range.paragraphPos + offset }),
			});
	});
	// Blocks do not overlap, so each block's sorted ranges concatenate in order. A section's
	// property change sits after the ranges of the block that ends the section.
	for (const section of sectionRevisionRanges(doc)) {
		const at = ranges.findIndex((range) => range.from > section.to);
		ranges.splice(at < 0 ? ranges.length : at, 0, { ...section, kind: 'sectionChange' });
	}
	// A table's one "Formatted Table" change spans the table, before the changes inside it.
	for (const { pos, node, revision } of tablesWithPropertyRevisions(doc)) {
		const at = ranges.findIndex((range) => range.from > pos);
		ranges.splice(at < 0 ? ranges.length : at, 0, {
			id: revision.id,
			author: revision.author,
			kind: 'tableChange',
			from: pos + 1,
			to: pos + node.nodeSize - 1,
			tablePos: pos,
		});
	}
	// A tracked row stands for the changes of its kind inside it, as Word lists one per row.
	const rows = rowRevisionRanges(doc);
	if (rows.length) {
		const folded = withRowRanges(doc, ranges, rows, (row) => ({ ...row }));
		ranges.splice(0, ranges.length, ...folded);
	}
	// A marked cell (inserted, deleted or merged) comes before the changes inside it.
	for (const cell of cellMarkRanges(doc)) {
		const at = ranges.findIndex((range) => range.from >= cell.from);
		ranges.splice(at < 0 ? ranges.length : at, 0, { ...cell, kind: cellMarkKind(doc, cell) });
	}
	return ranges;
}

/** The kind of the cell revision at `range`. */
const cellMarkKind = (doc: Node, range: { from: number }) =>
	cellMarkOf(doc.nodeAt(range.from - 1)!)!.kind as 'cellInsert' | 'cellDelete' | 'cellMerge';
const CELL_MARKS = new Set<RevisionRange['kind']>(['cellInsert', 'cellDelete', 'cellMerge']);

/** The ranges of one top-level block, positioned from its start. */
function collectBlockRanges(block: Node): RevisionRange[] {
	const ranges: RevisionRange[] = [];
	const visit = (node: Node, pos: number) => {
		const mark = paragraphMarkRevision(node);
		if (mark)
			ranges.push({
				id: mark.id,
				kind: 'paragraphMark',
				author: mark.author,
				paragraphPos: pos,
				from: pos + node.nodeSize - 1,
				to: pos + node.nodeSize - 1,
				...(mark.move?.name ? { move: mark.move.name } : {}),
			});
		const numbering = node.attrs.numberingRevision as Revision | null | undefined;
		if (node.type.name === 'paragraph' && numbering)
			ranges.push({
				id: numbering.id,
				kind: 'numberingChange',
				author: numbering.author,
				from: pos + 1,
				to: pos + node.nodeSize - 1,
				paragraphPos: pos,
			});
		const paragraph = paragraphFormattingRevision(node);
		if (paragraph)
			ranges.push({
				id: paragraph.id,
				kind: 'paragraphChange',
				author: paragraph.author,
				from: pos + 1,
				to: pos + node.nodeSize - 1,
				paragraphPos: pos,
			});
		if (!node.isInline) return;
		const revision = inlineTextRevision(node);
		const format = formattingRevision(node);
		if (revision && format)
			ranges.push({
				id: format.id,
				kind: 'formatChange',
				author: format.author,
				from: pos,
				to: pos + node.nodeSize,
			});
		if (!revision && !format) return;
		const kind = revision
			? revision.kind === 'insert' || revision.kind === 'moveTo'
				? 'insert'
				: 'delete'
			: 'formatChange';
		const id = String(revision?.id ?? format!.id);
		const move = revision?.move?.name;
		const author = String(revision?.author ?? format!.author);
		const last = ranges.at(-1);
		if (
			last &&
			last.id === id &&
			last.kind === kind &&
			last.author === author &&
			last.move === move &&
			last.to === pos
		)
			last.to = pos + node.nodeSize;
		else
			ranges.push({
				id,
				kind,
				from: pos,
				to: pos + node.nodeSize,
				author,
				...(move ? { move } : {}),
			});
	};
	visit(block, 0);
	block.descendants((node, pos) => visit(node, pos + 1));
	return ranges.sort((a, b) => a.from - b.from);
}

function revisionNear(view: EditorView): RevisionRange | undefined {
	const { ranges } = reviewQuery(view.state.doc);
	const { from, to } = view.state.selection;
	// A change inside a table or cell comes before the table's or cell's own change.
	const at = ranges.filter((range) => range.from < to && range.to > from);
	return (
		at.find((range) => range.kind !== 'tableChange' && !CELL_MARKS.has(range.kind)) ??
		at.find((range) => range.kind !== 'tableChange') ??
		at[0] ??
		ranges.find((r) => r.from >= to)
	);
}

export function hasAnyChange(view: EditorView | undefined): boolean {
	if (!view) return false;
	const doc = view.state.doc;
	const cached = reviewQuery(doc);
	return (cached.anyChange ??= Boolean(
		cached.ranges.length || hasNoteRevisions(doc) || hasSectionPartRevisions(doc),
	));
}
export function hasChangeAtCursor(view: EditorView | undefined): boolean {
	return Boolean(view && revisionNear(view));
}
/**
 * The change Review > Accept and Reject act on: the one at the selection, else the next one after
 * it. Hosts read its `author` to decide whether the current reviewer may resolve it.
 */
export function changeAtCursor(view: EditorView | undefined): RevisionRange | undefined {
	return view ? revisionNear(view) : undefined;
}

/**
 * The current ranges `range` resolves with: every range of the same revision id (re-located in
 * case the document changed since collection), for a move every range on either side of it, and
 * for a table inserted into a paragraph the break before it with every row.
 */
function linkedRanges(
	doc: Node,
	range: RevisionRange,
	current: readonly RevisionRange[] = reviewQuery(doc).ranges,
): RevisionRange[] {
	const linked = current.filter(
		(item) =>
			item.author === range.author &&
			((item.id === range.id && item.kind === range.kind) ||
				(range.move !== undefined && item.move === range.move)),
	);
	const split = linked.flatMap((item) => splitTableRanges(doc, current, item));
	return split.length ? [...new Set([...linked, ...split])] : linked;
}

/** Applies accept or reject to ranges in one transaction, mapping positions as text is removed. */
function resolveRanges(view: EditorView, ranges: RevisionRange[], mode: 'accept' | 'reject') {
	// Rows and paragraphs of tables with merged cells come and go too.
	let tr = view.state.tr.setMeta(RESTRUCTURE_TABLE_META, true);
	for (const range of ranges) {
		if (range.kind === 'paragraphMark' || CELL_MARKS.has(range.kind) || range.rowPos !== undefined)
			continue;
		if (range.kind === 'sectionChange') {
			resolveSectionRevisions(tr, mode, new Set([range.id]));
			continue;
		}
		if (range.kind === 'tableChange' && range.tablePos !== undefined) {
			resolveTablePropertyRevision(
				tr,
				tr.mapping.map(range.tablePos),
				mode,
				tableRevisionResolver(view),
			);
			continue;
		}
		const from = tr.mapping.map(range.from);
		const to = tr.mapping.map(range.to);
		// Word removes a list-number change either way; the list keeps its numbering.
		if (range.kind === 'numberingChange' && range.paragraphPos !== undefined) {
			tr.setNodeAttribute(tr.mapping.map(range.paragraphPos), 'numberingRevision', null);
			continue;
		}
		if (range.kind === 'paragraphChange' && range.paragraphPos !== undefined) {
			resolveParagraphFormatting(tr, tr.mapping.map(range.paragraphPos), mode);
			continue;
		}
		if (range.kind === 'formatChange') {
			resolveFormattingRange(tr, from, to, mode);
			continue;
		}
		const removeText = (mode === 'accept') === (range.kind === 'delete');
		if (removeText) {
			if (!emptySimpleFieldResult(tr, from, to)) tr.delete(from, to);
		} else {
			clearInlineTextRevisions(tr, from, to);
			tr = tr.removeMark(
				from,
				to,
				view.state.schema.marks[range.kind === 'insert' ? 'insertion' : 'deletion'],
			);
			if (range.kind === 'delete') restoreRunInsertions(tr, from, to);
		}
	}
	resolveRowRanges(
		tr,
		ranges.filter((range) => range.rowPos !== undefined),
		mode,
	);
	// Resolve text and formatting first, then boundaries from the end, so adjacent merges retain
	// the final paragraph's attributes and the transaction maps every original position once.
	for (const range of ranges
		.filter((range) => range.kind === 'paragraphMark')
		.sort((a, b) => b.from - a.from))
		if (range.paragraphPos !== undefined)
			resolveParagraphMarkRange(tr, tr.mapping.map(range.paragraphPos), mode);
	resolveCellMarks(
		view,
		tr,
		ranges.filter((range) => CELL_MARKS.has(range.kind)),
		mode,
	);
	return tr.setMeta(trackChangesPluginKey, { tracked: true, replay: true });
}

/** Accepting an insertion keeps the text; accepting a deletion removes it. Moves resolve both sides. */
export function acceptRevisionRange(view: EditorView, range: RevisionRange): void {
	if (!view.editable) return;
	const tr = resolveRanges(view, linkedRanges(view.state.doc, range), 'accept');
	settlePendingControls(view.state.doc, tr, 'accept');
	dispatchIsolatedCommand(
		view.state,
		(transaction) => view.dispatch(transaction),
		tr.scrollIntoView(),
	);
}
/** Rejecting an insertion removes the text; rejecting a deletion restores it. Moves resolve both sides. */
export function rejectRevisionRange(view: EditorView, range: RevisionRange): void {
	if (!view.editable) return;
	const tr = resolveRanges(view, linkedRanges(view.state.doc, range), 'reject');
	settlePendingControls(view.state.doc, tr, 'reject');
	dispatchIsolatedCommand(
		view.state,
		(transaction) => view.dispatch(transaction),
		tr.scrollIntoView(),
	);
}

export function acceptChangeAtCursor(view: EditorView): boolean {
	if (!view.editable) return false;
	const range = revisionNear(view);
	if (!range) return false;
	acceptRevisionRange(view, range);
	return true;
}
export function rejectChangeAtCursor(view: EditorView): boolean {
	if (!view.editable) return false;
	const range = revisionNear(view);
	if (!range) return false;
	rejectRevisionRange(view, range);
	return true;
}

/** Formatting changes: Word's Show Markup > Formatting and Accept All Formatting. */
const FORMATTING = new Set<RevisionRange['kind']>([
	'formatChange',
	'paragraphChange',
	'numberingChange',
	'sectionChange',
	'tableChange',
]);

/** Whether `range` passes Word's reviewer and formatting filters. */
export const rangeMatches = (range: RevisionRange, filter: RevisionFilter): boolean =>
	(!filter.authors || filter.authors.includes(range.author)) &&
	(filter.formatting === undefined || filter.formatting === FORMATTING.has(range.kind));

/**
 * Reject All on content inserted and then deleted: rejecting the deletion leaves the insertion
 * (`restoreRunInsertions`), which Reject All takes too, as Word does, when its reviewer is one the
 * filter names.
 */
function rejectRestoredInsertions(before: Node, tr: Transaction, filter: RevisionFilter): void {
	const hidden = new Set<string>();
	before.descendants((node) => {
		const holder =
			node.type.name === 'tableRow'
				? (node.attrs.properties as { insertion?: Revision } | null)?.insertion
				: (node.attrs.markInsertion as Revision | null | undefined);
		if (holder) hidden.add(String(holder.id));
		if (!node.isInline) return;
		// Text keeps the insertion in its run properties, an atom (picture, equation, field) in
		// its own format, which `clearInlineTextRevisions` turns back into its revision.
		const props = node.isText
			? (node.marks.find((mark) => mark.type.name === 'runProperties')?.attrs.props as {
					insertion?: Revision;
				} | null)
			: inlineNodeRun(node);
		if (props?.insertion) hidden.add(String(props.insertion.id));
	});
	if (!hidden.size) return;
	const restored = collectRevisionRanges(tr.doc)
		.filter(
			(range) =>
				(range.kind === 'insert' || range.kind === 'paragraphMark') &&
				hidden.has(range.id) &&
				rangeMatches(range, filter),
		)
		.sort((a, b) => b.from - a.from);
	for (const range of restored) {
		if (range.rowPos !== undefined) resolveRowRanges(tr, [range], 'reject', (pos) => pos);
		else if (range.kind === 'paragraphMark') {
			const pos = range.paragraphPos!;
			const node = tr.doc.nodeAt(pos);
			const next = node && tr.doc.resolve(pos + node.nodeSize).nodeAfter;
			if (next?.type.name === 'paragraph') resolveParagraphMarkRange(tr, pos, 'reject');
		} else if (!emptySimpleFieldResult(tr, range.from, range.to)) tr.delete(range.from, range.to);
	}
}

/** The authors, other than the rows' own, of the changes inside the tracked rows of `linked`. */
function otherAuthorsIn(
	linked: readonly RevisionRange[],
	current: readonly RevisionRange[],
): string[] {
	const rows = linked.filter((range) => range.rowPos !== undefined);
	const authors = new Set<string>();
	for (const inner of rows.length ? current : [])
		if (
			rows.some(
				(row) => inner.from >= row.from && inner.to <= row.to && inner.author !== row.author,
			)
		)
			authors.add(inner.author);
	return [...authors];
}

/**
 * The authors of the changes inside a tracked row other than the ones the row stands for (its own
 * kind and author), for example another reviewer's insertion in a row someone inserted. Resolving
 * the row keeps or removes it whole, so those changes go with it. A row or a paragraph mark that
 * is one change with other rows (`splitTableRanges`) counts those rows too. Empty for any other
 * range.
 */
export function otherChangeAuthorsInRow(doc: Node, range: RevisionRange): string[] {
	if (range.rowPos === undefined && range.kind !== 'paragraphMark') return [];
	const current = reviewQuery(doc).ranges;
	return otherAuthorsIn(linkedRanges(doc, range, current), current);
}

/**
 * The ranges that a bulk action limited to the reviewers `named` leaves pending: a tracked row with
 * another reviewer's change inside, which resolving the row would keep or remove too, and what is
 * one change with that row.
 */
function heldRanges(
	doc: Node,
	all: readonly RevisionRange[],
	named: readonly string[],
): Set<RevisionRange> {
	const held = new Set<RevisionRange>();
	const seen = new Set<RevisionRange>();
	for (const range of all) {
		if (range.rowPos === undefined || seen.has(range)) continue;
		const linked = linkedRanges(doc, range, all);
		const hold = otherAuthorsIn(linked, all).some((author) => !named.includes(author));
		for (const item of linked) {
			seen.add(item);
			if (hold) held.add(item);
		}
	}
	return held;
}

function applyToAll(view: EditorView, mode: 'accept' | 'reject', filter: RevisionFilter): boolean {
	if (!view.editable) return false;
	const all = reviewQuery(view.state.doc).ranges;
	const held = filter.authors && heldRanges(view.state.doc, all, filter.authors);
	const ranges = all.filter((range) => rangeMatches(range, filter) && !held?.has(range));
	const tr = resolveRanges(view, ranges, mode);
	if (mode === 'reject') rejectRestoredInsertions(view.state.doc, tr, filter);
	settlePendingControls(view.state.doc, tr, mode);
	const notes = resolveNoteRevisions(view.state.doc, tr.doc, mode, filter);
	const parts = resolveSectionPartRevisions(view.state.doc, mode, filter);
	if (!ranges.length && !notes && !parts) return false;
	if (notes) tr.step(notes);
	if (parts) tr.step(parts);
	dispatchIsolatedCommand(view.state, (transaction) => view.dispatch(transaction), tr);
	return true;
}
/** Accepts every change, or those `filter` names (reviewers, formatting only). */
export const acceptAllChanges = (view: EditorView, filter: RevisionFilter = {}): boolean =>
	applyToAll(view, 'accept', filter);
/** Rejects every change, or those `filter` names (reviewers, formatting only). */
export const rejectAllChanges = (view: EditorView, filter: RevisionFilter = {}): boolean =>
	applyToAll(view, 'reject', filter);

function navigate(view: EditorView, direction: 'next' | 'previous'): boolean {
	const ranges = collectRevisionRanges(view.state.doc);
	if (!ranges.length) return false;
	const { from, to } = view.state.selection;
	const target =
		direction === 'next'
			? (ranges.find((range) => range.from > to) ?? ranges[0])
			: ([...ranges].reverse().find((range) => range.to < from) ?? ranges.at(-1)!);
	if (!target) return false;
	view.dispatch(
		view.state.tr
			.setSelection(TextSelection.create(view.state.doc, target.from, target.to))
			.scrollIntoView(),
	);
	view.focus();
	return true;
}
export const goToNextChange = (view: EditorView): boolean => navigate(view, 'next');
export const goToPreviousChange = (view: EditorView): boolean => navigate(view, 'previous');
