// Editable ranges (`w:permStart` .. `w:permEnd`) whose paragraphs an edit moved, deleted or put
// others between. A marker between two blocks stays between the blocks that come there, and one in
// a deleted paragraph goes with it, so the range would open other text for editing than the editor
// showed. Each paragraph of such a range gets markers of its own instead: an unchanged one from the
// source, and a new or edited one from its `permissions`, which follow the text through edits.
// So do those of a range over table columns when a table's cells change: `w:colFirst` and
// `w:colLast` count cells, which are other cells then.
import { cellSourceBlocks, documentParagraphs } from './cell-blocks';
import { deepEqual } from './deep-equal';
import type { PermissionRange } from './form-field-model';
import { runPositions } from './inline-marker-positions';
import type { Block, Paragraph } from './model';
import { extentCovers, readPermissionStory, type PermissionExtent } from './permission-extents';
import { permissionId, permissionMarker, writeOwnRanges } from './permission-markers';
import { sourceElement, withoutHorizontalMerges } from './table-hmerge';
import { first, WORD_NS, type XmlElement } from './xml';

const idsOf = (paragraph: Paragraph | undefined) =>
	new Set((paragraph?.permissions ?? []).map(({ id }) => id));

/** Whether the range `id` runs through all of `paragraph`, as it does between its markers. */
const coversWhole = ({ permissions, runs }: Paragraph, id: string): boolean =>
	(permissions ?? []).some(
		(range) => range.id === id && range.from === 0 && range.to >= runPositions(runs).at(-1)!,
	);

/** The first and the last paragraph of `before` that changed places among those still there. */
function movedWindow(
	before: readonly Paragraph[],
	after: readonly Paragraph[],
): { from: number; to: number } | undefined {
	const places = new Map(before.map(({ id }, index) => [id, index]));
	const now = after.flatMap(({ id }) => places.get(id) ?? []);
	const were = [...now].sort((a, b) => a - b);
	const from = were.findIndex((place, index) => place !== now[index]);
	if (from < 0) return undefined;
	let to = were.length - 1;
	while (were[to] === now[to]) to--;
	return { from: were[from]!, to: were[to]! };
}

/** What says that a marker of a range stands outside the paragraph. */
const OUTSIDE = ['fromPrevious', 'toNext', 'startsOutside'] as const;

/** The ids of the ranges in `before` that no longer cover, between their markers, what they did. */
function brokenRanges(before: readonly Paragraph[], after: readonly Paragraph[]): Set<string> {
	const spans = new Map<string, { from: number; to: number }>();
	for (const [index, paragraph] of before.entries())
		for (const id of idsOf(paragraph)) {
			const span = spans.get(id);
			if (span) span.to = index;
			else spans.set(id, { from: index, to: index });
		}
	const broken = new Set<string>();
	if (!spans.size) return broken;
	const places = new Map(after.map(({ id }, index) => [id, index]));
	// One with a marker outside its paragraph that is gone from there was divided or taken away
	// (Restrict Editing). One that has its id, but is for others or ends elsewhere, is another one.
	for (const paragraph of before) {
		const place = places.get(paragraph.id);
		if (place === undefined) continue;
		const now = after[place]!.permissions ?? [];
		for (const range of paragraph.permissions ?? []) {
			const same = now.filter(
				({ id, group, user }) => id === range.id && group === range.group && user === range.user,
			);
			if (OUTSIDE.some((flag) => range[flag] && !same.some((other) => other[flag])))
				broken.add(range.id);
		}
	}
	const left = before.filter(({ id }) => places.has(id)).length;
	// Where paragraphs were both added and deleted, the writer puts the new ones in the place of the
	// old, and markers between blocks do not keep theirs.
	if (left < before.length && left < after.length) return new Set(spans.keys());
	const moved = movedWindow(before, after);
	/** Where the paragraph at `index` is now; the story's edges count as paragraphs that stay. */
	const placeOf = (index: number) =>
		index < 0 ? -1 : index < before.length ? places.get(before[index]!.id) : after.length;
	for (const [id, { from, to }] of spans) {
		// With the paragraph on each side: a marker between two blocks belongs to neither.
		if (moved && from - 1 <= moved.to && to + 1 >= moved.from) broken.add(id);
		for (let index = from; index <= to + 1; index++) {
			const [previous, next] = [placeOf(index - 1), placeOf(index)];
			const inside = index > from && index <= to;
			if (
				previous === undefined ||
				next === undefined ||
				next <= previous ||
				after.slice(previous + 1, next).some((added) => !inside || !coversWhole(added, id))
			) {
				broken.add(id);
				break;
			}
		}
	}
	return broken;
}

/** The rows of every table in `blocks`, with what the columns of a range count: their cells. */
const tableRows = (blocks: readonly Block[]): unknown[] =>
	blocks.flatMap((block) =>
		block.type === 'paragraph'
			? []
			: block.rows.flatMap((row, index) => [
					[
						block.id,
						block.rowProperties?.[index]?.gridBefore ?? 0,
						...row.map((cell) => [cell.gridSpan ?? 1, cell.paragraphs[0]?.id]),
					],
					...row.flatMap((cell) => tableRows(cellSourceBlocks(cell))),
				]),
	);
const cellsChanged = (before: readonly Block[], after: readonly Block[]) =>
	!deepEqual(tableRows(before), tableRows(after));

/** Whether a table is written again, with the cells of its legacy horizontal merges joined. */
function tablesWritten(before: readonly Block[], after: readonly Block[]): boolean {
	const base = new Map(before.map((block) => [block.id, block]));
	return after.some(
		(block) =>
			block.type === 'table' && base.has(block.id) && !deepEqual(block, base.get(block.id)),
	);
}

/** The ranges `paragraph` was given since it was read as `base`. */
const addedRanges = (paragraph: Paragraph, base: Paragraph | undefined): PermissionRange[] => {
	const known = idsOf(base);
	return base ? (paragraph.permissions ?? []).filter(({ id }) => !known.has(id)) : [];
};

/**
 * Whether a save must see the whole story to write its ranges: a range no longer covers what it
 * did (or may not, going by `sourceXml`), or there is a new one, whose id no marker elsewhere may
 * have.
 */
export function rangesNeedStory(
	before: readonly Block[],
	after: readonly Block[],
	sourceXml: string,
): boolean {
	const [base, next] = [documentParagraphs(before), documentParagraphs(after)];
	const byId = new Map(base.map((paragraph) => [paragraph.id, paragraph]));
	return (
		next.some((paragraph) => addedRanges(paragraph, byId.get(paragraph.id)).length > 0) ||
		brokenRanges(base, next).size > 0 ||
		(sourceXml.includes('colFirst') && cellsChanged(before, after)) ||
		(sourceXml.includes('hMerge') && tablesWritten(before, after))
	);
}

/** Ids that no marker of the story and no range of the model has. */
function freeIds(markers: readonly XmlElement[], paragraphs: readonly Paragraph[]): () => string {
	const used = new Set(markers.map((marker) => Number(permissionId(marker))));
	for (const paragraph of paragraphs) for (const id of idsOf(paragraph)) used.add(Number(id));
	let next = 0;
	return () => {
		while (used.has(++next));
		return String(next);
	};
}

const remove = (element: XmlElement) => element.parentNode?.removeChild(element);

/**
 * Prepares `story`, the source of the body, a header, a footer or a note, for `after` to be
 * written to it: the paragraphs of a range that no longer covers what it did get their own markers.
 */
export function splitMovedRanges(
	story: XmlElement,
	before: readonly Block[],
	after: readonly Block[],
): void {
	const markers = ['permStart', 'permEnd'].flatMap((name) =>
		Array.from(story.getElementsByTagNameNS(WORD_NS, name)),
	);
	if (!markers.length) return;
	const [base, next] = [documentParagraphs(before), documentParagraphs(after)];
	const baseById = new Map(base.map((paragraph) => [paragraph.id, paragraph]));
	const nextById = new Map(next.map((paragraph) => [paragraph.id, paragraph]));
	// The tables are read as the reader reads them, so that both find the same paragraphs.
	const { items, extents, displaced } = readPermissionStory(story, withoutHorizontalMerges);
	const broken = brokenRanges(base, next);
	const columns = [...extents.values()].filter((extent) => extent.columns);
	if (columns.length && cellsChanged(before, after)) for (const { id } of columns) broken.add(id);
	if (displaced.size && tablesWritten(before, after)) for (const id of displaced) broken.add(id);
	const freeId = freeIds(markers, next);
	const taken = new Set(markers.map((marker) => permissionId(marker) ?? ''));
	const ownRange = ({ group, user, from, to }: PermissionRange): PermissionRange => ({
		id: freeId(),
		...(group !== undefined && { group }),
		...(user !== undefined && { user }),
		from,
		to,
	});
	/** The unchanged paragraphs: their markers are copied in the source. */
	const unchanged = new Set<string>();
	for (const paragraph of next) {
		const source = baseById.get(paragraph.id);
		const own = (paragraph.permissions ?? []).filter(({ id }) => broken.has(id));
		if (
			source &&
			deepEqual(paragraph.runs, source.runs) &&
			deepEqual(
				own,
				(source.permissions ?? []).filter(({ id }) => broken.has(id)),
			)
		) {
			unchanged.add(paragraph.id);
			own.length = 0;
		}
		// The editor numbers a new range after those it knows; a marker it was not shown may have it.
		// And beside a range that is divided, the new ones take the place of its markers.
		const divided = source?.permissions?.some(({ id }) => broken.has(id));
		const added = addedRanges(paragraph, source).filter(
			({ id }) => (divided || taken.has(id)) && !broken.has(id),
		);
		if (own.length || added.length)
			writeOwnRanges(paragraph, {
				instead: new Set([...own, ...added].map(({ id }) => id)),
				ranges: [...own, ...added].map(ownRange),
			});
	}
	if (!broken.size) return;
	const document = story.ownerDocument!;
	const modeled = items.filter((item) => item.paragraph && !item.unmodeled);
	// Without the paragraph each `w:p` was read as, its ranges are closed rather than guessed.
	const paragraphs = new Map(
		modeled.length === base.length
			? modeled.map((item, index) => [item.paragraph, nextById.get(base[index]!.id)])
			: [],
	);
	const open = new Set<PermissionExtent>();
	const mark = (extent: PermissionExtent, id: string, name: 'permStart' | 'permEnd') =>
		permissionMarker(document, name, { ...extent, id });
	for (const item of items) {
		const own = item.paragraph ? item.markers : [item.marker];
		const target = item.paragraph && paragraphs.get(item.paragraph);
		const node = item.paragraph && sourceElement(item.paragraph);
		const keeps = !!target && unchanged.has(target.id);
		const ids = new Map<PermissionExtent, string>();
		if (node && keeps) {
			const properties = first(node, 'pPr');
			const content = properties ? properties.nextSibling : node.firstChild;
			for (const extent of open) {
				if (!extentCovers(extent, item.cell)) continue;
				ids.set(extent, freeId());
				node.insertBefore(mark(extent, ids.get(extent)!, 'permStart'), content);
			}
		}
		for (const marker of own) {
			if (!broken.has(permissionId(marker) ?? '')) continue;
			const written = sourceElement(marker);
			const extent = extents.get(marker);
			if (extent && marker === extent.start) {
				open.add(extent);
				if (item.paragraph && keeps && extentCovers(extent, item.cell)) {
					ids.set(extent, freeId());
					written.parentNode?.insertBefore(mark(extent, ids.get(extent)!, 'permStart'), written);
				}
			} else if (extent) {
				open.delete(extent);
				const id = ids.get(extent);
				if (id !== undefined)
					written.parentNode?.insertBefore(mark(extent, id, 'permEnd'), written);
				ids.delete(extent);
			}
			remove(written);
		}
		if (node) for (const [extent, id] of ids) node.appendChild(mark(extent, id, 'permEnd'));
	}
}
