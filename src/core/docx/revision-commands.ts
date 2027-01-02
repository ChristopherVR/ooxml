// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { joinPermissions } from './permissions';
import type { Block, DocumentModel, Paragraph, Revision } from './model';
import { restoreRunFormatting } from './restore-run-format';
import { restoreParagraphFormatting } from './restore-paragraph-format';
import { documentRevisionBlockLists } from './document-paragraphs';
import { isEmptyParagraph } from './paragraph-content';
import { deepEqual } from './deep-equal';
import { tablePropertyRevisions } from './property-revisions';
import {
	cellRevisionEntries,
	isCellRevisionKind,
	removeEmptyTable,
	resolveCellRevision,
} from './table-cell-revisions';
import { resolveProperties, sectionEntries } from './property-revision-entries';
import { settleModelControls } from './content-control-pending';
import { dropUnanchoredComments } from './revision-comments';

export interface RevisionEntry {
	id: string;
	kind: Revision['kind'];
	author: string;
	date?: string;
	paragraphId: string;
	/** Present for run-level revisions; absent for paragraph mark/format revisions. */
	runIndex?: number;
	/** The move a `moveFrom`/`moveTo` revision belongs to; both sides resolve together. */
	move?: { name: string; rangeId?: string };
	/** A whole-row insertion or deletion (`w:trPr/w:ins|w:del`): the table and its row. */
	row?: { tableId: string; index: number };
	/**
	 * A table's property changes (`w:tblPrChange`, `w:tblGridChange`, `w:trPrChange`,
	 * `w:tcPrChange`), listed and resolved together as Word's one "Formatted Table" revision.
	 */
	table?: { tableId: string };
	/** A section's property change (`w:sectPrChange`): the index of the section. */
	section?: { index: number };
	/** A tracked cell insertion, deletion or merge (`w:cellIns`, `w:cellDel`, `w:cellMerge`). */
	cell?: { tableId: string };
}

/** Formatting revisions: run, paragraph, table and section property changes. */
export const isFormattingRevision = (kind: Revision['kind']): boolean =>
	kind !== 'insert' &&
	kind !== 'delete' &&
	kind !== 'moveFrom' &&
	kind !== 'moveTo' &&
	!isCellRevisionKind(kind);

function paragraphsOf(blocks: Block[]): Paragraph[] {
	const paragraphs: Paragraph[] = [];
	for (const block of blocks)
		if (block.type === 'paragraph') paragraphs.push(block);
		else for (const row of block.rows) for (const cell of row) paragraphs.push(...cell.paragraphs);
	return paragraphs;
}

function documentParagraphs(model: DocumentModel): Paragraph[] {
	return documentRevisionBlockLists(model).flatMap(paragraphsOf);
}

/** Table and row revisions of a story's tables, keyed by the first paragraph they precede. */
function rowEntries(blocks: Block[]): Map<string, RevisionEntry[]> {
	const entries = new Map<string, RevisionEntry[]>();
	const add = (paragraphId: string, entry: RevisionEntry) =>
		entries.set(paragraphId, [...(entries.get(paragraphId) ?? []), entry]);
	for (const block of blocks)
		if (block.type === 'table') {
			// `w:tblGridChange` has no author: name the table's change after a revision that has one.
			const revisions = tablePropertyRevisions(block);
			const property = revisions.find((revision) => revision.author) ?? revisions[0];
			const firstId = block.rows[0]?.[0]?.paragraphs[0]?.id;
			if (property && firstId)
				add(firstId, {
					...property,
					kind: 'tableChange',
					paragraphId: firstId,
					table: { tableId: block.id },
				});
			block.rows.forEach((row, index) => {
				const revision = block.rowProperties?.[index]?.revision;
				const paragraphId = row[0]?.paragraphs[0]?.id;
				if (revision && paragraphId)
					add(paragraphId, {
						...revision,
						paragraphId,
						row: { tableId: block.id, index },
					});
			});
			for (const [paragraphId, cells] of cellRevisionEntries([block])) add(paragraphId, cells[0]!);
		}
	return entries;
}

/** Lists every row/run/paragraph revision in document order, for navigation and enumeration. */
export function listRevisions(model: DocumentModel): RevisionEntry[] {
	const entries: RevisionEntry[] = [];
	const rows = new Map(
		documentRevisionBlockLists(model).flatMap((blocks) => [...rowEntries(blocks)]),
	);
	const sections = sectionEntries(model);
	for (const paragraph of documentParagraphs(model)) {
		entries.push(...(rows.get(paragraph.id) ?? []));
		if (paragraph.markRevision)
			entries.push({ ...paragraph.markRevision, paragraphId: paragraph.id });
		if (paragraph.numberingRevision)
			entries.push({ ...paragraph.numberingRevision, paragraphId: paragraph.id });
		if (paragraph.formatRevision)
			entries.push({ ...paragraph.formatRevision, paragraphId: paragraph.id });
		paragraph.runs.forEach((run, runIndex) => {
			if (run.revision) entries.push({ ...run.revision, paragraphId: paragraph.id, runIndex });
			if (run.formatRevision)
				entries.push({ ...run.formatRevision, paragraphId: paragraph.id, runIndex });
		});
		const section = sections.get(paragraph.id);
		if (section) entries.push(section);
	}
	return entries;
}

export function findRevision(model: DocumentModel, id: string): RevisionEntry | undefined {
	return listRevisions(model).find((entry) => entry.id === id);
}

function mergeIntoNext(blocks: Block[], paragraphId: string): Block[] {
	const index = blocks.findIndex((b) => b.type === 'paragraph' && b.id === paragraphId);
	const next = blocks[index + 1];
	// An emptied paragraph before a table merges with nothing: it goes, as Word removes it.
	if (index >= 0 && next?.type === 'table' && isEmptyParagraph(blocks[index] as Paragraph))
		return [...blocks.slice(0, index), ...blocks.slice(index + 1)];
	if (index < 0 || !next || next.type !== 'paragraph')
		throw new Error(
			`Cannot resolve the paragraph mark revision on paragraph ${paragraphId}: there is no following paragraph to merge with (merging across a table boundary is not supported).`,
		);
	const current = blocks[index] as Paragraph;
	const { permissions: _permissions, ...rest } = next;
	const permissions = joinPermissions(current, next);
	const merged: Paragraph = {
		...rest,
		runs: [...current.runs, ...next.runs],
		...(permissions && { permissions }),
	};
	return [...blocks.slice(0, index), merged, ...blocks.slice(index + 2)];
}

/** All runs carrying one revision share the same wrapper `id`; ordered indices for splicing. */
function matchingRunIndices(paragraph: Paragraph, id: string): number[] {
	return paragraph.runs.reduce<number[]>((indices, run, index) => {
		if (run.revision?.id === id || run.formatRevision?.id === id) indices.push(index);
		return indices;
	}, []);
}
function updateRuns(
	model: DocumentModel,
	id: string,
	apply: (paragraph: Paragraph, runIndex: number) => void,
): DocumentModel {
	const next = structuredClone(model);
	for (const paragraph of documentParagraphs(next)) {
		const indices = matchingRunIndices(paragraph, id);
		if (!indices.length) continue;
		for (const index of [...indices].sort((a, b) => b - a)) apply(paragraph, index);
		if (!paragraph.runs.length) paragraph.runs.push({ text: '' });
		return next;
	}
	throw new Error(`No run revision with id ${id} was found.`);
}

/** Keeps the break: a mark inserted and then deleted is left as the insertion, else untracked. */
function keepMark(paragraph: Paragraph): void {
	if (paragraph.markRevision?.kind === 'delete' && paragraph.markInsertion)
		paragraph.markRevision = paragraph.markInsertion;
	else delete paragraph.markRevision;
	delete paragraph.markInsertion;
}

/** Resolve a paragraph boundary using the following paragraph's formatting when merging. */
export function resolveParagraphMark(
	model: DocumentModel,
	id: string,
	keepBreak: boolean,
): DocumentModel {
	const next = structuredClone(model);
	const paragraph = documentParagraphs(next).find((p) => p.markRevision?.id === id);
	if (!paragraph) throw new Error(`No paragraph mark revision with id ${id} was found.`);
	if (keepBreak) {
		keepMark(paragraph);
		return next;
	}
	for (const blocks of documentRevisionBlockLists(next)) {
		const lists: Block[][] = [
			blocks,
			...blocks.flatMap((block) =>
				block.type === 'table'
					? block.rows.flatMap((row) => row.map((cell) => cell.paragraphs))
					: [],
			),
		];
		for (const [index, list] of lists.entries()) {
			if (!list.includes(paragraph)) continue;
			// A cell's last mark ends the cell: Word never merges it away, so the break stays. It does
			// before a table too, which the paragraph's text cannot be part of.
			const beforeTable = list[list.indexOf(paragraph) + 1]?.type === 'table';
			if (
				(index > 0 && list.at(-1) === paragraph) ||
				(beforeTable && !isEmptyParagraph(paragraph))
			) {
				keepMark(paragraph);
				return next;
			}
			const merged = mergeIntoNext(list, paragraph.id);
			list.splice(0, list.length, ...merged);
			// A section break goes with its mark: the text before it joins the following section.
			const ended = list === next.blocks ? (next.sections?.slice(0, -1) ?? []) : [];
			const section = ended.findIndex((entry) => entry.endsAtBlockId === paragraph.id);
			if (section >= 0) next.sections!.splice(section, 1);
			return next;
		}
	}
	throw new Error(`Cannot locate the story containing paragraph ${paragraph.id}.`);
}

/** The blocks of each cell with nested tables: its paragraphs as they are now, and the tables. */
const cellBlockLists = (blocks: Block[]): Block[][] =>
	blocks.flatMap((block) =>
		block.type === 'table'
			? block.rows.flatMap((row) =>
					row.flatMap(({ paragraphs, sourceBlocks }) => {
						if (!sourceBlocks) return [];
						const byId = new Map(paragraphs.map((item) => [item.id, item]));
						return [sourceBlocks.map((item) => byId.get(item.id) ?? item)];
					}),
				)
			: [],
	);

/**
 * The revisions of a table one reviewer inserted into a paragraph when `id` is one of them: its rows,
 * then the paragraph mark that breaks the paragraph before it. Word lists them as one revision.
 */
function splitTableIds(model: DocumentModel, id: string): string[] | undefined {
	const lists = documentRevisionBlockLists(model);
	for (const blocks of [...lists, ...lists.flatMap(cellBlockLists)])
		for (const [index, block] of blocks.entries()) {
			const [, table, following] = blocks.slice(index, index + 3);
			const mark = block.type === 'paragraph' ? block.markRevision : undefined;
			if (table?.type !== 'table' || mark?.kind !== 'insert') continue;
			// Without a paragraph after the table there is nothing to join.
			if (following?.type !== 'paragraph') continue;
			const rows = table.rows.map((_, row) => table.rowProperties?.[row]?.revision);
			if (!rows.every((row) => row?.kind === 'insert' && row.author === mark.author)) continue;
			const ids = [...rows.map((row) => row!.id), mark.id];
			if (ids.includes(id)) return [...new Set(ids)];
		}
	return undefined;
}

/**
 * Revision ids resolved together with `id`: every side of the same move, a table inserted into a
 * paragraph with the break before it, or just `id`.
 */
export function linkedRevisionIds(model: DocumentModel, id: string): string[] {
	const entries = listRevisions(model);
	const move = entries.find((entry) => entry.id === id)?.move;
	if (!move) return splitTableIds(model, id) ?? [id];
	const ids = entries
		.filter(
			(entry) =>
				(entry.kind === 'moveFrom' || entry.kind === 'moveTo') && entry.move?.name === move.name,
		)
		.map((entry) => entry.id);
	return [...new Set([id, ...ids])];
}

function resolveLinked(
	model: DocumentModel,
	id: string,
	resolve: (model: DocumentModel, id: string) => DocumentModel,
): DocumentModel {
	if (!findRevision(model, id)) throw new Error(`No revision with id ${id} was found.`);
	let current = model;
	for (const linked of linkedRevisionIds(model, id))
		while (findRevision(current, linked)) current = resolve(current, linked);
	return current;
}

const acceptLinked = (model: DocumentModel, id: string): DocumentModel =>
	resolveLinked(model, id, acceptOne);
const rejectLinked = (model: DocumentModel, id: string): DocumentModel =>
	resolveLinked(model, id, rejectOne);

/**
 * Accepts one revision (both sides of a move): keeps insertions, drops deletions, clears format
 * markers. A comment whose whole range the accepted deletion took goes, with its replies.
 */
export const acceptRevision = (model: DocumentModel, id: string): DocumentModel =>
	settleModelControls(model, dropUnanchoredComments(model, acceptLinked(model, id)), 'accept');
/**
 * Rejects one revision (both sides of a move): drops insertions, restores deletions. A comment
 * whose whole range the rejected insertion took goes, with its replies.
 */
export const rejectRevision = (model: DocumentModel, id: string): DocumentModel =>
	settleModelControls(model, dropUnanchoredComments(model, rejectLinked(model, id)), 'reject');

function clearRunRevision(paragraph: Paragraph, runIndex: number): void {
	const run = paragraph.runs[runIndex];
	if (!run) return;
	// A run inserted and then deleted is left as the insertion when its deletion is rejected.
	if (run.revision?.kind === 'delete' && run.insertion) run.revision = run.insertion;
	else delete run.revision;
	delete run.insertion;
}

/** Keeps (`remove` false) or removes a tracked row; a table left without rows goes too. */
function resolveRow(model: DocumentModel, id: string, remove: boolean): DocumentModel {
	const next = structuredClone(model);
	for (const blocks of documentRevisionBlockLists(next))
		for (const [blockIndex, table] of blocks.entries()) {
			if (table.type !== 'table') continue;
			const index = table.rowProperties?.findIndex((row) => row.revision?.id === id) ?? -1;
			if (index < 0) continue;
			if (!remove) {
				const row = table.rowProperties![index]!;
				const kind = row.revision?.kind;
				// A row inserted and then deleted is left as the insertion when its deletion is rejected.
				if (row.insertion) row.revision = row.insertion;
				else delete row.revision;
				delete row.insertion;
				// Word's row revision takes in its cells' paragraph marks and text of the same kind.
				for (const cell of table.rows[index] ?? [])
					for (const paragraph of cell.paragraphs) {
						if (paragraph.markRevision?.kind === kind) keepMark(paragraph);
						for (const [at, run] of paragraph.runs.entries())
							if (run.revision?.kind === kind) clearRunRevision(paragraph, at);
					}
				return next;
			}
			table.rows.splice(index, 1);
			table.rowProperties!.splice(index, 1);
			if (!table.rows.length) removeEmptyTable(next, blocks, blockIndex);
			return next;
		}
	throw new Error(`No table row revision with id ${id} was found.`);
}

/**
 * Word 16 resolves a legacy list-number change either way by removing it: the list keeps its
 * current numbering (measured with Revisions.AcceptAll and RejectAll).
 */
function clearNumberingRevision(model: DocumentModel, id: string): DocumentModel {
	const next = structuredClone(model);
	for (const paragraph of documentParagraphs(next))
		if (paragraph.numberingRevision?.id === id) delete paragraph.numberingRevision;
	return next;
}

function acceptOne(model: DocumentModel, id: string): DocumentModel {
	const entry = findRevision(model, id);
	if (!entry) throw new Error(`No revision with id ${id} was found.`);
	if (entry.table || entry.section) return resolveProperties(model, entry, 'accept');
	if (entry.cell) return resolveCellRevision(model, id, 'accept');
	if (entry.row) return resolveRow(model, id, entry.kind === 'delete');
	if (entry.kind === 'formatChange')
		return updateRuns(model, id, (paragraph, runIndex) => {
			const run = paragraph.runs[runIndex]!;
			if (run.formatRevision?.id === id) delete run.formatRevision;
			else delete run.revision;
		});
	if (entry.kind === 'numberingChange') return clearNumberingRevision(model, id);
	if (entry.kind === 'paragraphChange') {
		const next = structuredClone(model);
		const paragraph = documentParagraphs(next).find((p) => p.formatRevision?.id === id)!;
		delete paragraph.formatRevision;
		return next;
	}
	if (entry.runIndex === undefined)
		return resolveParagraphMark(model, id, entry.kind === 'insert' || entry.kind === 'moveTo');
	if (entry.kind === 'insert' || entry.kind === 'moveTo')
		return updateRuns(model, id, (paragraph, runIndex) => {
			clearRunRevision(paragraph, runIndex);
		});
	return updateRuns(model, id, (paragraph, runIndex) => {
		paragraph.runs.splice(runIndex, 1);
	});
}

function rejectOne(model: DocumentModel, id: string): DocumentModel {
	const entry = findRevision(model, id);
	if (!entry) throw new Error(`No revision with id ${id} was found.`);
	if (entry.table || entry.section) return resolveProperties(model, entry, 'reject');
	if (entry.cell) return resolveCellRevision(model, id, 'reject');
	if (entry.row) return resolveRow(model, id, entry.kind === 'insert');
	if (entry.kind === 'formatChange')
		return updateRuns(model, id, (paragraph, index) =>
			restoreRunFormatting(paragraph.runs[index]!),
		);
	if (entry.kind === 'numberingChange') return clearNumberingRevision(model, id);
	if (entry.kind === 'paragraphChange') {
		const next = structuredClone(model);
		const paragraph = documentParagraphs(next).find((item) => item.formatRevision?.id === id)!;
		restoreParagraphFormatting(paragraph);
		return next;
	}
	if (entry.runIndex === undefined)
		return resolveParagraphMark(model, id, entry.kind === 'delete' || entry.kind === 'moveFrom');
	if (entry.kind === 'insert' || entry.kind === 'moveTo')
		return updateRuns(model, id, (paragraph, runIndex) => {
			paragraph.runs.splice(runIndex, 1);
		});
	return updateRuns(model, id, (paragraph, runIndex) => {
		clearRunRevision(paragraph, runIndex);
	});
}

/** Which revisions an "all" command resolves: Word's reviewer and formatting filters. */
export interface RevisionFilter {
	/** Only revisions by these reviewers (Show Markup > Specific People). */
	authors?: readonly string[];
	/** Only formatting changes (`true`), or only insertions, deletions and moves (`false`). */
	formatting?: boolean;
}

const matches = (entry: RevisionEntry, filter: RevisionFilter) =>
	(!filter.authors || filter.authors.includes(entry.author)) &&
	(filter.formatting === undefined || filter.formatting === isFormattingRevision(entry.kind));

function applyAll(
	model: DocumentModel,
	apply: (model: DocumentModel, id: string) => DocumentModel,
	filter: RevisionFilter,
): DocumentModel {
	let current = model;
	// Whole rows first: a removed row takes the revisions inside it along.
	const entries = listRevisions(model)
		.reverse()
		.filter((entry) => matches(entry, filter));
	for (const entry of [...entries.filter((item) => item.row), ...entries]) {
		const live = listRevisions(current).find(
			(item) => item.id === entry.id && item.kind === entry.kind,
		);
		if (!live) continue;
		current = apply(current, entry.id);
	}
	// Content inserted and then deleted shows its insertion once the deletion is rejected: Reject All
	// takes it too, as Word does.
	const hidden = new Set([
		...documentParagraphs(model).flatMap((paragraph) =>
			[paragraph.markInsertion, ...paragraph.runs.map((run) => run.insertion)].flatMap(
				(insertion) => insertion?.id ?? [],
			),
		),
		...documentRevisionBlockLists(model).flatMap((blocks) =>
			blocks.flatMap((block) =>
				block.type === 'table'
					? (block.rowProperties ?? []).flatMap((row) => row.insertion?.id ?? [])
					: [],
			),
		),
	]);
	for (const entry of hidden.size ? listRevisions(current).reverse() : [])
		if (
			hidden.delete(entry.id) &&
			entry.kind === 'insert' &&
			matches(entry, filter) &&
			// An inserted row that went took the insertions in its cells along.
			findRevision(current, entry.id)
		)
			current = apply(current, entry.id);
	const touched = new Set(entries.map((entry) => entry.paragraphId));
	for (const paragraph of current === model ? [] : documentParagraphs(current))
		if (touched.has(paragraph.id)) joinEqualRuns(paragraph);
	return dropUnanchoredComments(model, current);
}

/** Runs that hold something besides text: never joined with a neighbour. */
const OBJECT_RUN_KEYS = [
	'equation',
	'break',
	'noteReference',
	'noteMark',
	'noteSeparator',
	'ruby',
	'field',
	'fieldChar',
	'fieldCode',
	'formField',
	'symbol',
	'symbols',
	'positionalTab',
	'image',
	'literalSoftHyphens',
] as const;

/**
 * Joins neighbouring text runs that differ only by their text, as an edit of the same paragraph
 * without tracking leaves them (the editor holds one text node per formatting): resolving a
 * revision then saves the paragraph exactly as the same edit made untracked.
 */
function joinEqualRuns(paragraph: Paragraph): void {
	const plain = (run: Paragraph['runs'][number]) =>
		run.text !== '' && OBJECT_RUN_KEYS.every((key) => run[key] === undefined);
	const runs: Paragraph['runs'] = [];
	for (const run of paragraph.runs) {
		const last = runs.at(-1);
		if (last && plain(last) && plain(run)) {
			const { text: _a, ...left } = last;
			const { text: _b, ...right } = run;
			if (deepEqual(left, right)) {
				runs[runs.length - 1] = { ...last, text: last.text + run.text };
				continue;
			}
		}
		runs.push(run);
	}
	if (runs.length !== paragraph.runs.length) paragraph.runs = runs;
}

/** Accepts every revision, or those `filter` selects (one reviewer's, formatting only). */
export const acceptAllRevisions = (
	model: DocumentModel,
	filter: RevisionFilter = {},
): DocumentModel => settleModelControls(model, applyAll(model, acceptLinked, filter), 'accept');
/** Rejects every revision, or those `filter` selects. */
export const rejectAllRevisions = (
	model: DocumentModel,
	filter: RevisionFilter = {},
): DocumentModel => settleModelControls(model, applyAll(model, rejectLinked, filter), 'reject');
