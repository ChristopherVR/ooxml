/**
 * collaboration-reconcile.ts: Granular Y.Doc reconciliation for collaborative
 * editing.
 *
 * `writeSlidesToYDoc` replaces the entire pptx:slides array on every write,
 * which makes concurrent edits collide at document granularity (last writer
 * wins for the whole deck). `reconcileSlidesInYDoc` instead diffs the desired
 * slide state against the live Y.Doc and only mutates what changed:
 *
 *  - slides and elements are matched by `id`; unchanged ones keep their Y.Map
 *    instance so concurrent field edits merge via Yjs
 *  - scalar / complex fields are compared and only set when different
 *  - textBody is edited in place (minimal char-level diff via
 *    collaboration-text-merge.ts) when its canonical decoded form differs;
 *    wholesale replacement is only a fallback
 *  - a field of which this page has what it was shown stays as the room holds it, with what
 *    the reader left out (collaboration-kept-values.ts)
 *  - removed items are deleted, new ones inserted at their position; moves
 *    are delete+reinsert (Yjs has no move primitive), of as few items as
 *    possible, because an edit made at the same time to an item that is
 *    reinserted is lost
 *
 * All mutations run in a single transaction tagged with LOCAL_SYNC_ORIGIN (or
 * a caller-supplied origin) so observers can ignore their own writes.
 */

import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';

import { getAssetsMap, pruneUnusedAssets, reconcileAssetFields } from './collaboration-assets';
import { type CollaborationMedia, collaborationMedia } from './collaboration-media';
import { filesInUse } from './collaboration-media-scan';
import { type EditPlace, isLoggedKey, type RoomEdits, roomEdits } from './collaboration-edits';
import { forgetLiveText } from './collaboration-live-text';
import { isLeftAlone, keptText, roomTextOf } from './collaboration-kept-values';
import { collectSharedMedia, sharedValue, stringifyShared } from './collaboration-media-token';
import { isPlainValue } from './collaboration-plain-value';
import { isRefusedSlideField } from './collaboration-remote-values';
import { ELEMENT_OWN, SLIDE_OWN } from './collaboration-resource-fields';
import type { YArrayLike, YDocLike, YjsFactories, YMapLike } from './collaboration-sync';
import {
	collectHostMediaIds,
	COMPLEX_ELEMENT_FIELDS,
	COMPLEX_SLIDE_FIELDS,
	notePublishing,
	SCALAR_ELEMENT_KEYS,
	SCALAR_SLIDE_KEYS,
	sharedElementRecord,
	slideFields,
	writeElementToYMap,
	writeSlideToYMap,
	YDOC_SLIDES_KEY,
} from './collaboration-sync';
import {
	decodeDelta,
	type DeltaOp,
	encodeSegmentsToDelta,
	isYTextLike,
	writeTextDelta,
} from './collaboration-text-codec';
import { hasCollaborationTextLease } from './collaboration-text-lease';
import { hasSourceText, sharedTextsOf } from './collaboration-shared-texts';
import { isYTextEditable, mergeDeltaIntoYText } from './collaboration-text-merge';
import { at } from '../../../geometry/indexed';
import { longestIncreasing } from '../../../geometry/longest-increasing';

export { createRoomBaseline, type RoomBaseline } from './collaboration-baseline';
export { noteLiveText } from './collaboration-live-text';
export { awaitedValues, type EditStep, notedEdits, roomEdits } from './collaboration-edits';
export { rebaseSlides } from './collaboration-rebase';
export { tryRebaseSlides, type SlideRebaseResult } from './collaboration-checked-rebase';
export { rebaseTextSegments } from './collaboration-rebase-text';

/** Transaction origin used for local reconcile writes. */
export const LOCAL_SYNC_ORIGIN = 'pptx-viewer:local-sync';

function jsonEqual(a: unknown, b: unknown): boolean {
	if (a === b) return true;
	try {
		return JSON.stringify(a) === JSON.stringify(b);
	} catch {
		// What the room holds is nested too deep to compare.
		return false;
	}
}

function reconcileScalars(
	ymap: YMapLike,
	rec: Record<string, unknown>,
	keys: ReadonlySet<string>,
	elsewhere: ReadonlySet<string>,
	skipKey?: string,
): void {
	for (const key of keys) {
		if (key === skipKey) {
			continue;
		}
		const current = ymap.get(key);
		// A page-local URL is written as its media token (collaboration-media-token.ts).
		const next = sharedValue(rec[key], key, current);
		// A shared type under the key is of a version that knows it. Nothing was shown for it.
		const isDone = isPlainValue(current)
			? jsonEqual(current, next) || isLeftAlone(key, current, next, elsewhere)
			: next === undefined;
		if (isDone) {
			continue;
		}
		if (next === undefined) {
			ymap.delete(key);
		} else {
			ymap.set(key, next);
		}
	}
}

function reconcileComplexFields(
	ymap: YMapLike,
	rec: Record<string, unknown>,
	fields: Readonly<Record<string, string>>,
	elsewhere: ReadonlySet<string>,
	place: EditPlace,
	edits: RoomEdits | undefined,
	isKept?: (field: string) => boolean,
): void {
	for (const [original, prefixed] of Object.entries(fields)) {
		const current = ymap.get(prefixed);
		const own = rec[original] === undefined ? undefined : stringifyShared(rec[original], current);
		if (own === undefined && isKept?.(original)) continue;
		const next =
			current === own
				? own
				: keptText(original, roomTextOf(ymap, prefixed, place, edits), own, elsewhere);
		if (edits && isLoggedKey(prefixed)) {
			edits.write(ymap, place, prefixed, next);
			continue;
		}
		if (next === undefined) {
			if (current !== undefined) {
				ymap.delete(prefixed);
			}
		} else if (current !== next) {
			ymap.set(prefixed, next);
		}
	}
}

/**
 * Bring `ymap.textBody` in line with `rec.textSegments`, preferring a
 * character-level in-place merge (so concurrent typing on one element
 * converges) and falling back to a wholesale Y.Text replacement.
 *
 * Exported for the live-patch channel (collaboration-live-patch.ts), which
 * writes interim editor text into the doc mid-edit and must use the exact same
 * merge path as this reconcile pass.
 */
export function reconcileElementTextBody(
	ymap: YMapLike,
	rec: Record<string, unknown>,
	factories: YjsFactories,
	prepared?: DeltaOp[],
): void {
	const segments = rec.textSegments;
	const current = ymap.get('textBody');
	if (!Array.isArray(segments)) {
		if (current !== undefined && !hasSourceText(rec)) {
			ymap.delete('textBody');
		}
		return;
	}
	const previous = isYTextLike(current) ? current.toDelta() : undefined;
	const desiredDelta = prepared ?? encodeSegmentsToDelta(segments);
	const desired = decodeDelta(desiredDelta);
	const existing = previous && decodeDelta(previous);
	if (
		existing !== undefined &&
		(jsonEqual(existing, desired) || isLeftAlone('textSegments', existing, desired, ELEMENT_OWN))
	) {
		return;
	}
	// Prefer an in-place minimal edit so concurrent edits to the same text
	// element merge at character granularity instead of element-level LWW.
	if (isYTextEditable(current) && mergeDeltaIntoYText(current, desiredDelta)) {
		return;
	}
	const ytext = factories.createText();
	writeTextDelta(desiredDelta, ytext);
	ymap.set('textBody', ytext);
}

export function reconcileElementYMap(
	ymap: YMapLike,
	element: PptxElement,
	factories: YjsFactories,
	assets: YMapLike,
	media?: CollaborationMedia,
	slideId?: string,
	edits?: RoomEdits,
): void {
	const rec = sharedElementRecord(element, media);
	const ownsText = hasCollaborationTextLease(ymap, element);
	reconcileScalars(ymap, rec, SCALAR_ELEMENT_KEYS, ELEMENT_OWN, ownsText ? 'text' : undefined);
	const place = [slideId, element.id] as const;
	reconcileComplexFields(ymap, rec, COMPLEX_ELEMENT_FIELDS, ELEMENT_OWN, place, edits);
	if (!ownsText) {
		reconcileElementTextBody(ymap, rec, factories);
	}
	reconcileAssetFields(rec.id as string, rec, ymap, assets, slideId);
}

interface ReconcileAdapter<T> {
	idOf: (item: T) => string | undefined;
	create: (item: T, previous?: YMapLike) => YMapLike;
	update: (ymap: YMapLike, item: T) => void;
}

function mapIdAt(arr: YArrayLike, index: number): string | undefined {
	const entry = arr.get(index) as YMapLike | undefined;
	if (!entry || typeof entry.get !== 'function') {
		return undefined;
	}
	const id = entry.get('id');
	return typeof id === 'string' ? id : undefined;
}

/**
 * Indices of the maps whose id already appeared earlier in `arr`.
 *
 * Two peers that insert the same item concurrently (typically two clients
 * seeding one empty room with the same deck at the same moment) leave both
 * copies in the merged array. The first copy wins everywhere: readers skip the
 * later ones and the next write deletes them. Every peer converges on the same
 * array order, so every peer keeps the same copy.
 */
function laterDuplicateIndices(arr: YArrayLike): number[] {
	const seen = new Set<string>();
	const duplicates: number[] = [];
	for (let i = 0; i < arr.length; i++) {
		const id = mapIdAt(arr, i);
		if (id === undefined) {
			continue;
		}
		if (seen.has(id)) {
			duplicates.push(i);
		} else {
			seen.add(id);
		}
	}
	return duplicates;
}

/** Indices of the maps that must be rebuilt to reach the order of `items`: the fewest possible. */
function movedIndices<T>(
	arr: YArrayLike,
	items: readonly T[],
	adapter: ReconcileAdapter<T>,
	skip: ReadonlySet<number>,
): number[] {
	const indexOf = new Map<string, number>();
	for (let i = 0; i < arr.length; i++) {
		const id = skip.has(i) ? undefined : mapIdAt(arr, i);
		if (id !== undefined) {
			indexOf.set(id, i);
		}
	}
	const current = items.map((item) => indexOf.get(adapter.idOf(item) ?? '') ?? -1);
	const stays = longestIncreasing(current);
	return current.filter((index, position) => index >= 0 && !stays.has(position));
}

/**
 * Reconcile a Y.Array of Y.Maps against a desired item list, matching by id.
 * Items without a string id fall back to positional matching. An id repeated
 * in `items` is written once, at its first position.
 */
function reconcileYArrayById<T>(
	arr: YArrayLike,
	desired: readonly T[],
	adapter: ReconcileAdapter<T>,
): void {
	const desiredIds = new Set<string>();
	const items = desired.filter((item) => {
		const id = adapter.idOf(item);
		if (typeof id !== 'string') {
			return true;
		}
		if (desiredIds.has(id)) {
			return false;
		}
		desiredIds.add(id);
		return true;
	});

	// Pass 1: delete maps whose id is gone or repeated (the first copy stays), and
	// those of moved items, which pass 2 writes again at their new position.
	const stale = new Set(laterDuplicateIndices(arr));
	const rebuilt = new Map<string, YMapLike>();
	const moves = movedIndices(arr, items, adapter, stale);
	if (moves.length > 0) {
		const byId = new Map(items.map((item) => [adapter.idOf(item), item]));
		for (const index of moves) {
			stale.add(index);
			const id = mapIdAt(arr, index)!;
			// An integrated map loses its fields on deletion. Serialize with the
			// old map still live so unchanged media keeps its original wire value.
			rebuilt.set(id, adapter.create(byId.get(id)!, arr.get(index) as YMapLike));
		}
	}
	for (let i = arr.length - 1; i >= 0; i--) {
		const id = mapIdAt(arr, i);
		if (id !== undefined && (stale.has(i) || !desiredIds.has(id))) {
			arr.delete(i, 1);
		}
	}

	// Pass 2: walk desired order; update in place, move, or insert.
	for (let pos = 0; pos < items.length; pos++) {
		const item = at(items, pos);
		const id = adapter.idOf(item);
		const idAtPos = pos < arr.length ? mapIdAt(arr, pos) : undefined;

		if (id === undefined) {
			// Positional fallback for id-less items.
			if (pos < arr.length && idAtPos === undefined) {
				adapter.update(arr.get(pos) as YMapLike, item);
			} else {
				arr.insert(pos, [adapter.create(item)]);
			}
			continue;
		}

		if (idAtPos === id) {
			adapter.update(arr.get(pos) as YMapLike, item);
			continue;
		}

		let foundAt = -1;
		for (let j = pos + 1; j < arr.length; j++) {
			if (mapIdAt(arr, j) === id) {
				foundAt = j;
				break;
			}
		}
		const map =
			rebuilt.get(id) ??
			adapter.create(item, foundAt >= 0 ? (arr.get(foundAt) as YMapLike) : undefined);
		if (foundAt >= 0) arr.delete(foundAt, 1);
		arr.insert(pos, [map]);
	}

	// Pass 3: trim trailing leftovers.
	if (arr.length > items.length) {
		arr.delete(items.length, arr.length - items.length);
	}
}

const isYArrayLike = (value: unknown): value is YArrayLike =>
	typeof value === 'object' &&
	value !== null &&
	typeof (value as YArrayLike).insert === 'function' &&
	typeof (value as YArrayLike).toArray === 'function';

export function reconcileSlideYMap(
	ymap: YMapLike,
	slide: PptxSlide,
	factories: YjsFactories,
	assets: YMapLike,
	media?: CollaborationMedia,
	edits?: RoomEdits,
): void {
	const rec = slideFields(slide);
	reconcileScalars(ymap, rec, SCALAR_SLIDE_KEYS, SLIDE_OWN);
	reconcileComplexFields(ymap, rec, COMPLEX_SLIDE_FIELDS, SLIDE_OWN, [slide.id], edits, (field) =>
		isRefusedSlideField(slide as unknown as Record<string, unknown>, field),
	);

	const listOf = (key: 'elements' | 'notesShapes'): YArrayLike => {
		const existing = ymap.get(key);
		if (isYArrayLike(existing)) return existing;
		const created = factories.createArray();
		ymap.set(key, created);
		return created;
	};
	const adapterFor = (noted?: RoomEdits): ReconcileAdapter<PptxElement> => ({
		idOf: (el) => (typeof el.id === 'string' ? el.id : undefined),
		create: (el, previous) => {
			const map = factories.createMap();
			writeElementToYMap(el, map, factories, assets, media, slide.id, noted, previous);
			return map;
		},
		update: (map, el) => reconcileElementYMap(map, el, factories, assets, media, slide.id, noted),
	});
	reconcileYArrayById(listOf('elements'), slide.elements, adapterFor(edits));
	const { notesShapes = [] } = slide;
	// A slide of an older room has no such list until its notes page has an object.
	if (notesShapes.length > 0 || ymap.get('notesShapes') !== undefined) {
		// `edits` is about the slide's own elements, whose ids these may share.
		reconcileYArrayById(listOf('notesShapes'), notesShapes, adapterFor());
	}
}

/**
 * Delete the later copies of any slide id that appears more than once in the
 * document (see `laterDuplicateIndices`). Returns whether anything changed; a
 * document without duplicates is left untouched and emits no update.
 */
export function removeDuplicateSlidesInYDoc(
	ydoc: YDocLike,
	origin: unknown = LOCAL_SYNC_ORIGIN,
): boolean {
	const arr = ydoc.getArray(YDOC_SLIDES_KEY);
	// Read-only check first, so a document without copies gets no transaction.
	if (laterDuplicateIndices(arr).length === 0) {
		return false;
	}
	let removed = false;
	ydoc.transact(() => {
		// Locate the copies only now: a host's beforeTransaction listener may have
		// changed the array as the transaction started, which would make positions
		// found before it point at the wrong slides.
		const duplicates = laterDuplicateIndices(arr);
		for (let i = duplicates.length - 1; i >= 0; i--) {
			arr.delete(duplicates[i], 1);
		}
		removed = duplicates.length > 0;
	}, origin);
	return removed;
}

/**
 * Granular local -> Y.Doc sync: mutate only what changed, inside one
 * transaction tagged with `origin` (default LOCAL_SYNC_ORIGIN) so the
 * caller's own observer can skip the resulting events. The bytes of the
 * pictures and media the slides use follow in their own transactions, with
 * the same origin (see collaboration-media.ts).
 */
export function reconcileSlidesInYDoc(
	slides: readonly PptxSlide[],
	ydoc: YDocLike,
	factories: YjsFactories,
	origin: unknown = LOCAL_SYNC_ORIGIN,
): void {
	const assets = getAssetsMap(ydoc);
	const media = collaborationMedia(ydoc);
	const texts = sharedTextsOf(ydoc);
	const shared = collectSharedMedia(
		() =>
			ydoc.transact(() => {
				const hosted = collectHostMediaIds(slides, ydoc, media);
				if (hosted) media.assertHosted(hosted);
				notePublishing(ydoc, slides);
				if (hosted) media.publishHosted(hosted);
				const arr = ydoc.getArray(YDOC_SLIDES_KEY);
				const edits = roomEdits(ydoc, arr);
				reconcileYArrayById<PptxSlide>(arr, slides, {
					idOf: (slide) => (typeof slide.id === 'string' ? slide.id : undefined),
					create: (slide, previous) => {
						const map = factories.createMap();
						writeSlideToYMap(slide, map, factories, assets, media, edits, previous);
						return map;
					},
					update: (map, slide) => reconcileSlideYMap(map, slide, factories, assets, media, edits),
				});
				edits.finish(arr, origin);
				texts?.note();
				pruneUnusedAssets(assets, filesInUse(ydoc).assets);
			}, origin),
		media.dataUrlIds(),
	);
	forgetLiveText(ydoc);
	void media.upload(shared, origin);
}
