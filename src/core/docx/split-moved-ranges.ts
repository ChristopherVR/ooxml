// Editable ranges (`w:permStart` .. `w:permEnd`) of paragraphs an edit moved, such as the items of a
// repeating section put in another order. A marker between two blocks stays between the blocks that
// come there, so the range would open other text for editing than the one it was given to.
import { documentParagraphs } from './cell-blocks';
import type { Block } from './model';
import { extentCovers, readPermissionStory, type PermissionExtent } from './permission-extents';
import { first, getW, WORD_NS, type XmlElement } from './xml';

/**
 * The ids of the ranges to split: those that open text between the first and the last
 * paragraph that changed places. Empty when none did.
 */
function movedRanges(before: readonly Block[], after: readonly Block[]): Set<string> {
	const base = documentParagraphs(before);
	const known = new Set(base.map(({ id }) => id));
	const next = documentParagraphs(after).filter(({ id }) => known.has(id));
	const kept = new Set(next.map(({ id }) => id));
	const source = base.filter(({ id }) => kept.has(id));
	const differs = source.map(({ id }, index) => id !== next[index]?.id);
	const from = differs.indexOf(true);
	if (from < 0) return new Set();
	const ids = (list: typeof source) =>
		list.flatMap(({ permissions }) => (permissions ?? []).map(({ id }) => id));
	const to = differs.lastIndexOf(true) + 1;
	return new Set(ids(source.slice(from, to)));
}

/**
 * Whether a save must see the whole story to write its ranges: some moved, or a paragraph has one
 * it had not, whose id no marker elsewhere may have.
 */
export function rangesNeedStory(before: readonly Block[], after: readonly Block[]): boolean {
	const base = new Map(documentParagraphs(before).map((paragraph) => [paragraph.id, paragraph]));
	return (
		documentParagraphs(after).some(({ id, permissions }) => {
			const known = base.get(id);
			return (
				known &&
				permissions?.some((range) => !known.permissions?.some((other) => other.id === range.id))
			);
		}) || movedRanges(before, after).size > 0
	);
}

const remove = (element: XmlElement) => element.parentNode?.removeChild(element);

/**
 * Gives each paragraph of such a range markers of its own in `story`, the source of the body, a
 * header, a footer or a note, before `after` is written to it: the writer then keeps them with the paragraph wherever it goes.
 */
export function splitMovedRanges(
	story: XmlElement,
	before: readonly Block[],
	after: readonly Block[],
): void {
	const document = story.ownerDocument!;
	const starts = Array.from(document.getElementsByTagNameNS(WORD_NS, 'permStart'));
	const moved = starts.length ? movedRanges(before, after) : undefined;
	if (!moved?.size) return;
	const { items, extents } = readPermissionStory(story);
	let serial = Math.max(0, ...starts.map((element) => Number(getW(element, 'id')) || 0));
	const open = new Set<PermissionExtent>();
	/** A marker for the paragraph alone, so without the columns the range had in its table. */
	const own = (marker: XmlElement, id: string) => {
		marker.setAttributeNS(WORD_NS, 'w:id', id);
		for (const name of ['colFirst', 'colLast', 'displacedByCustomXml'])
			marker.removeAttributeNS(WORD_NS, name);
	};
	for (const item of items) {
		const extentAt = (marker: XmlElement) => {
			const extent = extents.get(marker);
			return extent && moved.has(extent.id) ? extent : undefined;
		};
		if (!item.paragraph) {
			const extent = extentAt(item.marker);
			if (!extent) continue;
			if (item.marker === extent.start) open.add(extent);
			else open.delete(extent);
			remove(item.marker);
			continue;
		}
		const { paragraph, markers, cell } = item;
		const ids = new Map<PermissionExtent, string>();
		const properties = first(paragraph, 'pPr');
		const content = properties ? properties.nextSibling : paragraph.firstChild;
		for (const extent of open) {
			if (!extentCovers(extent, cell)) continue;
			const copy = extent.start.cloneNode(true) as XmlElement;
			ids.set(extent, String(++serial));
			own(copy, String(serial));
			paragraph.insertBefore(copy, content);
		}
		for (const marker of markers) {
			const extent = extentAt(marker);
			if (!extent) continue;
			if (marker === extent.start) {
				open.add(extent);
				if (!extentCovers(extent, cell)) remove(marker);
				else ids.set(extent, extent.id);
			} else {
				const id = ids.get(extent);
				if (id === undefined) remove(marker);
				else own(marker, id);
				open.delete(extent);
				ids.delete(extent);
			}
		}
		for (const id of ids.values()) {
			const end = document.createElementNS(WORD_NS, 'w:permEnd');
			end.setAttributeNS(WORD_NS, 'w:id', id);
			paragraph.appendChild(end);
		}
	}
	// The starts that stayed in their paragraphs are copied until here with what they said.
	for (const extent of new Set(extents.values()))
		if (moved.has(extent.id) && extent.start.parentNode) own(extent.start, extent.id);
}
