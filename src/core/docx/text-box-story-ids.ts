// Word writes a text box twice (a `wps` Choice and a VML Fallback) with the same story, but gives
// the fallback copy's bookmarks their own `w:id`s, its paragraphs their own `w14:paraId` and
// `w14:textId`, and its hyperlinks and pictures their own relationship ids to the same targets.
// These helpers compare the two copies without those ids, and turn a copy of the edited Choice
// story into a fallback story that keeps the fallback's ids.
import { buildXml } from '../xml/index';
import { getW, REL_NS, WORD_NS, type XmlElement } from './xml';

/** What a relationship id of the part points at (type, target and mode), or `undefined` when the
 * part declares no such id. Two ids with the same description are interchangeable in the part. */
export type RelationshipResolver = (id: string) => string | undefined;

/** Every relationship-valued attribute (`r:id`, `r:embed`, `r:link`...) in `story`. */
function relationshipAttributes(story: XmlElement): Attr[] {
	const found: Attr[] = [];
	const holders = [story, ...(Array.from(story.getElementsByTagName('*')) as XmlElement[])];
	for (const holder of holders)
		for (const attribute of Array.from(holder.attributes))
			if (attribute.namespaceURI === REL_NS) found.push(attribute);
	return found;
}

const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';
const PARAGRAPH_IDS = ['paraId', 'textId'] as const;

function bookmarkMarkers(story: XmlElement): XmlElement[] {
	return Array.from(story.getElementsByTagNameNS(WORD_NS, '*')).filter(
		(element) => element.localName === 'bookmarkStart' || element.localName === 'bookmarkEnd',
	) as XmlElement[];
}

/** The distinct bookmark `w:id`s of `story`, in the order they first appear. */
export function bookmarkIdOrder(story: XmlElement): string[] {
	const order: string[] = [];
	for (const marker of bookmarkMarkers(story)) {
		const id = getW(marker, 'id');
		if (id !== undefined && !order.includes(id)) order.push(id);
	}
	return order;
}

function setBookmarkId(marker: XmlElement, id: string): void {
	marker.setAttributeNS(WORD_NS, 'w:id', id);
}

/** Elements carrying `w14:paraId` or `w14:textId` (paragraphs and table rows), in order. */
function idHolders(story: XmlElement): XmlElement[] {
	return (Array.from(story.getElementsByTagNameNS(WORD_NS, '*')) as XmlElement[]).filter(
		(element) => element.localName === 'p' || element.localName === 'tr',
	);
}

/** `story` as XML with bookmark ids numbered by first appearance, paragraph ids removed and, with
 * `resolve`, each relationship id replaced by what it points at, so two copies of one story that
 * differ only in those ids give the same text. */
export function storyKey(story: XmlElement, resolve?: RelationshipResolver): string {
	const copy = story.cloneNode(true) as XmlElement;
	const order = bookmarkIdOrder(copy);
	for (const marker of bookmarkMarkers(copy)) {
		const id = getW(marker, 'id');
		if (id !== undefined) setBookmarkId(marker, String(order.indexOf(id)));
	}
	for (const holder of idHolders(copy))
		for (const local of PARAGRAPH_IDS) holder.removeAttributeNS(W14_NS, local);
	if (resolve)
		for (const attribute of relationshipAttributes(copy)) {
			const target = resolve(attribute.value);
			if (target !== undefined) attribute.value = `rel:${target}`;
		}
	return buildXml(copy);
}

/** Gives each relationship id in `copy` the fallback's id for the same target, where the
 * fallback has one, so its own relationships stay in use. Other ids are valid in the part. */
function adoptFallbackRelationships(
	copy: XmlElement,
	fallback: XmlElement,
	resolve: RelationshipResolver,
): void {
	const byTarget = new Map<string, string>();
	for (const attribute of relationshipAttributes(fallback)) {
		const target = resolve(attribute.value);
		if (target !== undefined && !byTarget.has(target)) byTarget.set(target, attribute.value);
	}
	for (const attribute of relationshipAttributes(copy)) {
		const target = resolve(attribute.value);
		const id = target === undefined ? undefined : byTarget.get(target);
		if (id !== undefined) attribute.value = id;
	}
}

/**
 * Gives `copy` (a clone of the edited Choice story, about to replace `fallback`) the fallback's
 * ids: a bookmark keeps the fallback's `w:id` for its name (or, for a marker whose start is not in
 * the story, the id at the same place in the pre-edit stories, from `choiceIds` and the
 * fallback's order), a bookmark new to the story gets an id from `nextId` (the part's annotation
 * id allocator, so it stays unique in the part), and each paragraph or row takes the
 * `w14:paraId` and `w14:textId` of the fallback's at the same place. With `resolve`, a
 * relationship id takes the fallback's id for the same target.
 */
export function adoptFallbackIds(
	copy: XmlElement,
	fallback: XmlElement,
	choiceIds: string[],
	nextId: () => string,
	resolve?: RelationshipResolver,
): void {
	if (resolve) adoptFallbackRelationships(copy, fallback, resolve);
	const byName = new Map<string, string>();
	for (const marker of bookmarkMarkers(fallback)) {
		const name = getW(marker, 'name');
		const id = getW(marker, 'id');
		if (marker.localName === 'bookmarkStart' && name && id !== undefined && !byName.has(name))
			byName.set(name, id);
	}
	const fallbackOrder = bookmarkIdOrder(fallback);
	const byPlace = new Map<string, string>();
	choiceIds.forEach((id, index) => {
		const target = fallbackOrder[index];
		if (target !== undefined) byPlace.set(id, target);
	});
	const mapped = new Map<string, string>();
	const markers = bookmarkMarkers(copy);
	// Starts first, so an end written before its start still pairs with it.
	for (const marker of markers) {
		const id = getW(marker, 'id');
		const name = getW(marker, 'name');
		if (marker.localName !== 'bookmarkStart' || id === undefined || mapped.has(id)) continue;
		const known = name ? byName.get(name) : undefined;
		if (known !== undefined) mapped.set(id, known);
	}
	const used = new Set(mapped.values());
	for (const marker of markers) {
		const id = getW(marker, 'id');
		if (id === undefined) continue;
		let target = mapped.get(id);
		if (target === undefined) {
			const place = byPlace.get(id);
			target = place !== undefined && !used.has(place) ? place : nextId();
			mapped.set(id, target);
			used.add(target);
		}
		setBookmarkId(marker, target);
	}
	const sources = idHolders(fallback);
	for (const [index, holder] of idHolders(copy).entries()) {
		const source = sources[index];
		for (const local of PARAGRAPH_IDS) {
			holder.removeAttributeNS(W14_NS, local);
			const value = source?.localName === holder.localName && source.getAttributeNS(W14_NS, local);
			if (value) holder.setAttributeNS(W14_NS, `w14:${local}`, value);
		}
	}
}
