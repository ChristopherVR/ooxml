// The items of a repeating section in the editor: a new item before or after one, or an item
// deleted, for a section around paragraphs, in a table cell or around table rows, nested ones
// included. A new item copies the one beside it with its controls emptied (`reset-item.ts`) and
// shares no id with it. Nothing is changed when the section, a lock or its data forbids it.
import { mapStoryBlocks } from '../cell-blocks';
import { isContentControlLocked, type ContentControl } from '../content-control-model';
import { mapBlockLists } from '../mail-merge/stories';
import { createDocument, type Block, type DocumentModel, type Note, type Table } from '../model';
import { acceptAllRevisions, listRevisions } from '../revision-commands';
import { cleanCopy, copyableDrawings } from './clean-copy';
import { forEachControl } from './controls';
import { copyUnder, freshControls } from './environment';
import { resetBlocks, resetRowUnits, type ResetOptions } from './reset-item';
import { sectionBindingState } from './section-binding-check';
import type { SectionDataLimits } from './section-data';
import { itemAround, type ItemPlace } from './section-place';
import { repeatingSectionProperties } from '../content-control';

export type SectionItemEdit = 'before' | 'after' | 'delete';

/** Why an item is not added or deleted. */
export type SectionItemRefusal =
	/** `w15:doNotAllowInsertDeleteSection`. */
	| 'fixed'
	/** A lock on the item, what is around it or (to delete it) a control in it. */
	| 'locked'
	/** A section keeps one item at least. */
	| 'last'
	/** A merged cell runs on past the item's rows. */
	| 'merged'
	/** The items are in a cell with a table in it: such a cell is saved with the blocks it has. */
	| 'nested'
	/** The table around the items holds something its writer cannot keep in changed rows or cells. */
	| 'table'
	/** A drawing that only its source XML describes. */
	| 'drawing'
	/** The section's custom XML could not be kept in step. */
	| 'data';

export interface SectionItemResult {
	blocks: Block[];
	/** The paragraph the caret goes to: the first of the new item, or of the item beside a deleted one. */
	focus: string;
	/** The notes with the copies of the ones a new item refers to. */
	footnotes?: Note[];
	endnotes?: Note[];
	/** The comments on the copied item alone: their ids are on the copy too, to be made new. */
	copiedComments?: string[];
	/** The id of each copied table, and the table it copies. */
	copiedTables: Map<string, string>;
}

export interface SectionItemOptions extends ResetOptions {
	/** The blocks are the document's body: only its bound controls are kept in step with their data. */
	body?: boolean;
	/** Note ids in use beside the model's notes (separators). */
	reservedNoteIds?: Iterable<string>;
	/** What the sections' custom XML allows (`sectionDataLimits`). */
	dataLimits?: SectionDataLimits;
	/** Draws the id of a copied note, given the ones in use; the lowest free one without it. */
	newNoteId?: (used: ReadonlySet<string>) => string;
	/** Ends the block ids of the copy; without it one that no block of the document ends with. */
	copySuffix?: string;
}

const paragraphsIn = (blocks: readonly Block[]) => {
	const found: Parameters<Parameters<typeof mapStoryBlocks>[1]>[0][] = [];
	mapStoryBlocks([...blocks], (paragraph) => (found.push(paragraph), paragraph));
	return found;
};

/** The comments whose text is all in `item`, a part of `blocks`. */
function commentsOnlyIn(item: readonly Block[], blocks: readonly Block[]): Set<string> {
	const count = (list: readonly Block[]) => {
		const runs = new Map<string, number>();
		for (const paragraph of paragraphsIn(list))
			for (const run of paragraph.runs)
				for (const id of run.commentIds ?? []) runs.set(id, (runs.get(id) ?? 0) + 1);
		return runs;
	};
	const all = count(blocks);
	return new Set([...count(item)].flatMap(([id, runs]) => (all.get(id) === runs ? [id] : [])));
}

/** Whether a vertical merge crosses the item's first or last row. */
function crossesMerge({ level, from, to }: ItemPlace): boolean {
	if (level.kind !== 'rows') return false;
	const continues = (unit: Block | undefined) =>
		unit?.type === 'table' &&
		(unit.rows[0] ?? []).some((cell) => cell.verticalMerge === 'continue');
	return continues(level.units[from]) || continues(level.units[to]);
}

function refusalFor(
	place: ItemPlace,
	edit: SectionItemEdit,
	supported: boolean,
): SectionItemRefusal | undefined {
	const unit = place.level.units.slice(place.from, place.to);
	if (repeatingSectionProperties(place.section).fixedItems) return 'fixed';
	// A group leaves the controls in it to their own locks.
	if (place.around.some((c) => c.kind !== 'group' && isContentControlLocked(c, 'content')))
		return 'locked';
	if (edit === 'delete') {
		if (place.items.length < 2) return 'last';
		const { section, item } = place;
		let locked = [section, item].some((control) => isContentControlLocked(control, 'content'));
		const outside = new Set([...place.around, section].map((control) => control.id));
		forEachControl(unit, (control) => {
			if (!outside.has(control.id)) locked ||= isContentControlLocked(control, 'control');
		});
		if (locked) return 'locked';
	}
	if (crossesMerge(place)) return 'merged';
	if (place.level.besideTable) return 'nested';
	if (place.level.fixedTable) return 'table';
	if (!supported) return 'data';
	if (edit !== 'delete' && !paragraphsIn(unit).every(copyableDrawings)) return 'drawing';
	return undefined;
}

/** Every control id of the document and of `blocks`. */
function usedControlIds(model: DocumentModel, blocks: readonly Block[]): Set<string> {
	const used = new Set<string>();
	const add = (control: ContentControl) => used.add(control.id);
	mapBlockLists(model, (list) => (forEachControl(list, add), list));
	forEachControl(blocks, add);
	return used;
}

/** A key that makes new block ids of the old ones. */
function copySuffix(model: DocumentModel, blocks: readonly Block[]): string {
	const ids = new Set<string>();
	const add = (list: Block[]) => {
		for (const block of list) ids.add(block.id);
		return list;
	};
	mapBlockLists(model, add);
	mapBlockLists({ ...createDocument(), blocks: [...blocks] }, add);
	let serial = 1;
	const taken = (suffix: string) => [...ids].some((id) => id.endsWith(suffix));
	while (taken(`-item${serial}`)) serial++;
	return `-item${serial}`;
}

const lowestFree = (used: ReadonlySet<string>) => {
	let next = 1;
	while (used.has(String(next))) next++;
	return String(next);
};

/** Copies of notes for a new item, under ids no note has. */
function noteCopies(
	model: DocumentModel,
	suffix: string,
	used: Set<string>,
	{ reservedNoteIds = [], newNoteId = lowestFree }: SectionItemOptions,
) {
	const lists = { footnote: model.footnotes, endnote: model.endnotes };
	const taken = new Set([
		...[...(model.footnotes ?? []), ...(model.endnotes ?? [])].map((note) => note.id),
		...reservedNoteIds,
	]);
	const changed: { footnotes?: Note[]; endnotes?: Note[] } = {};
	const copyNote = (reference: { kind: 'footnote' | 'endnote'; id: string }) => {
		const { kind } = reference;
		const source = lists[kind]?.find((note) => note.id === reference.id);
		if (!source) return undefined;
		const id = newNoteId(taken);
		taken.add(id);
		const rekey = (block: string) => `${block}${suffix}`;
		const blocks = mapStoryBlocks(
			source.blocks,
			(paragraph) => {
				const env = { used, rekey, copyNote: () => undefined };
				return { ...cleanCopy(paragraph, env), id: rekey(paragraph.id) };
			},
			rekey,
		);
		const copy = { ...source, id, blocks: freshControls(blocks, { used }, () => false) };
		const list = [...lists[kind]!, copy];
		lists[kind] = list;
		changed[kind === 'footnote' ? 'footnotes' : 'endnotes'] = list;
		return id;
	};
	return { changed, copyNote };
}

/** The table ids of a copy, each with the one it copies. */
function pairTables(
	source: readonly Block[],
	copy: readonly Block[],
	pairs: Map<string, string>,
): void {
	const tables = (blocks: readonly Block[]): Table[] =>
		blocks.flatMap((block) =>
			block.type === 'table'
				? [
						block,
						...block.rows.flatMap((row) => row.flatMap((cell) => tables(cell.sourceBlocks ?? []))),
					]
				: [],
		);
	const originals = tables(source);
	tables(copy).forEach((table, index) => {
		const original = originals[index];
		if (table.id && original) pairs.set(table.id, original.id);
	});
}

/**
 * Adds an item before or after the one around paragraph `id` of `blocks` (a story of `model`), or
 * deletes it. Undefined when the paragraph is in no item.
 */
export function editSectionItem(
	model: DocumentModel,
	blocks: readonly Block[],
	id: string,
	edit: SectionItemEdit,
	options: SectionItemOptions = {},
): SectionItemResult | SectionItemRefusal | undefined {
	const place = itemAround(blocks, id);
	if (!place) return undefined;
	const { level, from, to, depth } = place;
	const { units } = level;
	const data = sectionBindingState(place, model, options.body === true);
	const limit = options.dataLimits?.get(place.section.id);
	const held = limit === 'all' || (limit === 'add' && edit !== 'delete');
	const refused = refusalFor(place, edit, data.supported && !held);
	if (refused) return refused;
	const copiedTables = new Map<string, string>();
	const firstId = (list: readonly Block[]) => paragraphsIn(list)[0]?.id ?? id;
	if (edit === 'delete') {
		const left = [...units.slice(0, from), ...units.slice(to)];
		const inSection = (index: number) =>
			level.chains[index]?.some((control) => control.id === place.section.id) === true;
		const beside = inSection(to) ? units[to]! : units[from - 1]!;
		return { blocks: level.replace(left), focus: firstId([beside]), copiedTables };
	}
	// The copy holds the text as it stands: the item's pending revisions stay the item's.
	const item = units.slice(from, to);
	const plain = { ...createDocument(), blocks: item };
	const accepted = listRevisions(plain).length ? acceptAllRevisions(plain).blocks : item;
	const source = accepted.length ? accepted : item;
	const suffix = options.copySuffix ?? copySuffix(model, blocks);
	const rekey = (key: string) => (key ? `${key}${suffix}` : key);
	const used = usedControlIds(model, blocks);
	const notes = noteCopies(model, suffix, used, options);
	const comments = options.body ? commentsOnlyIn(units.slice(from, to), blocks) : new Set<string>();
	const env = {
		used,
		rekey,
		comments,
		copyNote: options.body ? notes.copyNote : () => undefined,
	};
	const reset = { ...options, keep: (control: ContentControl) => !data.ofItem(control) };
	const emptied =
		level.kind === 'blocks'
			? resetBlocks(source, depth, reset)
			: resetRowUnits(source as Table[], depth, reset);
	const outside = new Set([...place.around, place.section].map((control) => control.id));
	const clean = mapStoryBlocks(emptied, (paragraph) => cleanCopy(paragraph, env));
	const copy = copyUnder(clean, env, (control) => outside.has(control.id), rekey);
	if (level.kind === 'blocks') pairTables(emptied, copy, copiedTables);
	else
		emptied.forEach((row, index) => {
			const cells = (unit: Block | undefined) =>
				(unit as Table).rows.flatMap((r) => r.flatMap((cell) => cell.sourceBlocks ?? []));
			pairTables(cells(row), cells(copy[index]), copiedTables);
		});
	const at = edit === 'before' ? from : to;
	return {
		blocks: level.replace([...units.slice(0, at), ...copy, ...units.slice(at)]),
		focus: firstId(copy),
		...notes.changed,
		...(comments.size && { copiedComments: [...comments] }),
		copiedTables,
	};
}
