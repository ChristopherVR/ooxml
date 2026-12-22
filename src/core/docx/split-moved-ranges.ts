// Editable ranges (`w:permStart` .. `w:permEnd`) whose paragraphs an edit moved, deleted or put
// others between. A marker between two blocks stays between the blocks that come there, and one in
// a deleted paragraph goes with it, so the range would open other text for editing than the editor
// showed. Each paragraph of such a range gets markers of its own instead: an unchanged one from the
// source, and a new or edited one from its `permissions`, which follow the text through edits.
import { documentParagraphs } from './cell-blocks';
import { deepEqual } from './deep-equal';
import type { PermissionRange } from './form-field-model';
import { runPositions } from './inline-marker-positions';
import type { Block, Paragraph } from './model';
import { extentCovers, readPermissionStory, type PermissionExtent } from './permission-extents';
import { permissionMarker, writeOwnRanges } from './permission-markers';
import { first, getW, WORD_NS, type XmlElement } from './xml';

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

/** The ranges `paragraph` was given since it was read as `base`. */
const addedRanges = (paragraph: Paragraph, base: Paragraph | undefined): PermissionRange[] => {
	const known = idsOf(base);
	return base ? (paragraph.permissions ?? []).filter(({ id }) => !known.has(id)) : [];
};

/**
 * Whether a save must see the whole story to write its ranges: a range no longer covers what it
 * did, or there is a new one, whose id no marker elsewhere may have.
 */
export function rangesNeedStory(before: readonly Block[], after: readonly Block[]): boolean {
	const [base, next] = [documentParagraphs(before), documentParagraphs(after)];
	const byId = new Map(base.map((paragraph) => [paragraph.id, paragraph]));
	return (
		next.some((paragraph) => addedRanges(paragraph, byId.get(paragraph.id)).length > 0) ||
		brokenRanges(base, next).size > 0
	);
}

/** Ids that no marker of the story and no range of the model has. */
function freeIds(markers: readonly XmlElement[], paragraphs: readonly Paragraph[]): () => string {
	const used = new Set(markers.map((marker) => Number(getW(marker, 'id'))));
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
	const broken = brokenRanges(base, next);
	const freeId = freeIds(markers, next);
	const taken = new Set(markers.map((marker) => getW(marker, 'id') ?? ''));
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
		const added = addedRanges(paragraph, source).filter(
			({ id }) => taken.has(id) && !broken.has(id),
		);
		if (own.length || added.length)
			writeOwnRanges(paragraph, {
				instead: new Set([...own, ...added].map(({ id }) => id)),
				ranges: [...own, ...added].map(ownRange),
			});
	}
	if (!broken.size) return;
	const document = story.ownerDocument!;
	const { items, extents } = readPermissionStory(story);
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
		const keeps = !!target && unchanged.has(target.id);
		const ids = new Map<PermissionExtent, string>();
		if (item.paragraph && keeps) {
			const properties = first(item.paragraph, 'pPr');
			const content = properties ? properties.nextSibling : item.paragraph.firstChild;
			for (const extent of open) {
				if (!extentCovers(extent, item.cell)) continue;
				ids.set(extent, freeId());
				item.paragraph.insertBefore(mark(extent, ids.get(extent)!, 'permStart'), content);
			}
		}
		for (const marker of own) {
			if (!broken.has(getW(marker, 'id') ?? '')) continue;
			const extent = extents.get(marker);
			if (extent && marker === extent.start) {
				open.add(extent);
				if (item.paragraph && keeps && extentCovers(extent, item.cell)) {
					ids.set(extent, freeId());
					marker.parentNode?.insertBefore(mark(extent, ids.get(extent)!, 'permStart'), marker);
				}
			} else if (extent) {
				open.delete(extent);
				const id = ids.get(extent);
				if (id !== undefined) marker.parentNode?.insertBefore(mark(extent, id, 'permEnd'), marker);
				ids.delete(extent);
			}
			remove(marker);
		}
		if (item.paragraph)
			for (const [extent, id] of ids) item.paragraph.appendChild(mark(extent, id, 'permEnd'));
	}
}
