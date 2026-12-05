// The bookmark markers of a rewritten paragraph whose anchors (text-anchors.ts) were moved with its
// text: each marker goes exactly to its anchor. A marker read in the paragraph keeps its element
// (and the hyperlink, field, control or tracked change it was read in); an edge the paragraph did
// not hold before (a new bookmark, or one an edit carried here from another paragraph) gets a new
// element with the bookmark's `w:id`; a marker whose edge is no longer here is dropped. A name in
// `bookmarks` without an anchor (added by code that does not place anchors) is written around the
// whole paragraph, as before anchors existed.
import type { InlineMarker } from './inline-markers';
import type { Paragraph } from './model';
import { paragraphTextLength, type TextAnchor } from './text-anchors';
import { getW, makeW, named, WORD_NS, type XmlDocument, type XmlElement } from './xml';

/** The bookmark `w:id`s of the part being written. */
export interface BookmarkIds {
	/** The id of the named bookmark: the one it was read with, else a new one, the same for both ends. */
	idFor(name: string): string;
	/** The name of the bookmark a `w:id` was read with. */
	nameOf(id: string): string | undefined;
}

/**
 * The bookmark ids of `doc`, read before any paragraph is rewritten (so a marker an edit removes is
 * still known); new names take ids from `nextId`.
 */
export function bookmarkIds(doc: XmlDocument, nextId: () => string): BookmarkIds {
	const read = { ids: new Map<string, string>(), names: new Map<string, string>() };
	for (const start of Array.from(doc.getElementsByTagNameNS(WORD_NS, 'bookmarkStart'))) {
		const id = getW(start, 'id');
		const name = getW(start, 'name');
		if (id === undefined || !name) continue;
		if (!read.ids.has(name)) read.ids.set(name, id);
		if (!read.names.has(id)) read.names.set(id, name);
	}
	const source = () => read;
	const added = new Map<string, string>();
	return {
		idFor(name) {
			const known = source().ids.get(name) ?? added.get(name);
			if (known !== undefined) return known;
			const id = nextId();
			added.set(name, id);
			return id;
		},
		nameOf: (id) => source().names.get(id),
	};
}

/** A bookmark marker at its character position, for `placeMarkers`. */
export interface AnchoredMarker {
	element: XmlElement;
	position: number;
	/** The same position: only smart tag and custom XML edges are restored from where they were read. */
	source: number;
	opening: boolean;
	container?: XmlElement;
	revision?: XmlElement;
}

function newMarker(doc: XmlDocument, edge: TextAnchor['edge'], id: string, name: string) {
	const element = makeW(doc, edge === 'start' ? 'bookmarkStart' : 'bookmarkEnd');
	element.setAttributeNS(WORD_NS, 'w:id', id);
	if (edge === 'start') element.setAttributeNS(WORD_NS, 'w:name', name);
	return element;
}

/**
 * The bookmark markers of `paragraph` at its anchors. `read` are the bookmark markers read in the
 * paragraph's source; any of them not returned is dropped.
 */
export function anchoredBookmarkMarkers(
	doc: XmlDocument,
	paragraph: Paragraph,
	read: readonly InlineMarker[],
	ids: BookmarkIds,
): AnchoredMarker[] {
	const unused = new Map<string, InlineMarker[]>();
	for (const marker of read) {
		const start = named(marker.element, 'bookmarkStart');
		const id = getW(marker.element, 'id');
		const name = start
			? getW(marker.element, 'name')
			: id === undefined
				? undefined
				: ids.nameOf(id);
		if (!name) continue;
		const key = `${start ? 'start' : 'end'}:${name}`;
		unused.set(key, [...(unused.get(key) ?? []), marker]);
	}
	const anchors = (paragraph.bookmarkAnchors?.anchors ?? []).filter((anchor) => !anchor.block);
	const length = paragraphTextLength(paragraph.runs);
	// Names given to the paragraph without anchors cover it whole.
	const anchored = new Set(anchors.map((anchor) => anchor.name));
	for (const name of paragraph.bookmarks ?? []) {
		if (anchored.has(name)) continue;
		anchored.add(name);
		anchors.push({ name, edge: 'start', offset: 0 }, { name, edge: 'end', offset: length });
	}
	const seen = new Set<string>();
	return anchors.flatMap((anchor): AnchoredMarker[] => {
		const key = `${anchor.edge}:${anchor.name}`;
		// A name holds one start and one end.
		if (seen.has(key)) return [];
		seen.add(key);
		const source = unused.get(key)?.shift();
		const position = Math.min(Math.max(0, anchor.offset), length);
		const opening = anchor.edge === 'start';
		if (!source)
			return [
				{
					element: newMarker(doc, anchor.edge, ids.idFor(anchor.name), anchor.name),
					position,
					source: position,
					opening,
				},
			];
		return [
			{
				element: source.element,
				position,
				source: position,
				opening,
				...(source.container && { container: source.container }),
				...(source.revision && { revision: source.revision }),
			},
		];
	});
}

const BLOCKS = new Set(['p', 'tbl', 'sdt', 'customXml', 'sectPr']);

/**
 * Removes the end Word wrote between blocks, after `node`, for a bookmark the edit deleted: a
 * whole-paragraph bookmark's end follows the paragraph mark (`block` anchors), and would otherwise
 * be left without its start.
 */
export function dropDeletedBlockEnds(
	node: XmlElement,
	paragraph: Paragraph,
	base: Paragraph | undefined,
	ids: BookmarkIds,
): void {
	const kept = new Set((paragraph.bookmarkAnchors?.anchors ?? []).map((anchor) => anchor.name));
	const gone = new Set(
		(base?.bookmarkAnchors?.anchors ?? [])
			.filter((anchor) => anchor.block && anchor.edge === 'end' && !kept.has(anchor.name))
			.map((anchor) => anchor.name),
	);
	if (!gone.size) return;
	for (let sibling = node.nextSibling; sibling;) {
		const next = sibling.nextSibling;
		if (sibling.nodeType === 1) {
			const element = sibling as XmlElement;
			if (element.namespaceURI === WORD_NS && BLOCKS.has(element.localName)) break;
			const id = named(element, 'bookmarkEnd') ? getW(element, 'id') : undefined;
			const name = id === undefined ? undefined : ids.nameOf(id);
			if (name && gone.has(name)) element.parentNode?.removeChild(element);
		}
		sibling = next;
	}
}
