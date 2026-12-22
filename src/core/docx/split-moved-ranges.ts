// Editable ranges (`w:permStart` .. `w:permEnd`) of paragraphs an edit moved, such as the items of a
// repeating section put in another order. A marker between two blocks stays between the blocks that
// come there, so the range would open other text for editing than the one it was given to.
import { documentParagraphs } from './cell-blocks';
import type { Block } from './model';
import { first, getW, isElement, named, WORD_NS, type XmlDocument, type XmlElement } from './xml';

/**
 * Which ranges stay as they are, given the ids of ranges: those of no paragraph between the first
 * and the last one that changed places. Undefined when none did.
 */
function unmovedRanges(before: readonly Block[], after: readonly Block[]): Set<string> | undefined {
	const base = documentParagraphs(before);
	const known = new Set(base.map(({ id }) => id));
	const next = documentParagraphs(after).filter(({ id }) => known.has(id));
	const kept = new Set(next.map(({ id }) => id));
	const source = base.filter(({ id }) => kept.has(id));
	const differs = source.map(({ id }, index) => id !== next[index]?.id);
	const from = differs.indexOf(true);
	if (from < 0) return undefined;
	const ids = (list: typeof source) =>
		list.flatMap(({ permissions }) => (permissions ?? []).map(({ id }) => id));
	const to = differs.lastIndexOf(true) + 1;
	const unmoved = new Set(ids([...source.slice(0, from), ...source.slice(to)]));
	for (const id of ids(source.slice(from, to))) unmoved.delete(id);
	return unmoved;
}

/**
 * Gives each paragraph of such a range markers of its own in `document`, the source before `after`
 * is written to it: the writer then keeps them with the paragraph wherever it goes.
 */
export function splitMovedRanges(
	document: XmlDocument,
	before: readonly Block[],
	after: readonly Block[],
): void {
	const starts = Array.from(document.getElementsByTagNameNS(WORD_NS, 'permStart'));
	const unmoved = starts.length ? unmovedRanges(before, after) : undefined;
	if (!unmoved) return;
	const moved = new Set(starts.map((element) => getW(element, 'id') ?? ''));
	for (const id of unmoved) moved.delete(id);
	let serial = Math.max(0, ...starts.map((element) => Number(getW(element, 'id')) || 0));
	/** The ranges open here, by the id the file has, and in the paragraph by the id they get there. */
	const open = new Map<string, XmlElement>();
	const visit = (parent: XmlElement, paragraph?: Map<string, string>): void => {
		for (const node of Array.from(parent.childNodes).filter(isElement)) {
			const id = getW(node, 'id') ?? '';
			if (named(node, 'permStart') && moved.has(id)) {
				open.set(id, node);
				if (paragraph) paragraph.set(id, id);
				else parent.removeChild(node);
			} else if (named(node, 'permEnd') && moved.has(id)) {
				const own = paragraph?.get(id);
				if (own === undefined) parent.removeChild(node);
				else node.setAttributeNS(WORD_NS, 'w:id', own);
				open.delete(id);
				paragraph?.delete(id);
			} else if (named(node, 'p') && !paragraph) {
				const ids = new Map<string, string>();
				const properties = first(node, 'pPr');
				const content = properties ? properties.nextSibling : node.firstChild;
				for (const [range, start] of open) {
					const copy = start.cloneNode(true) as XmlElement;
					ids.set(range, String(++serial));
					copy.setAttributeNS(WORD_NS, 'w:id', String(serial));
					node.insertBefore(copy, content);
				}
				visit(node, ids);
				for (const own of ids.values()) {
					const end = document.createElementNS(WORD_NS, 'w:permEnd');
					end.setAttributeNS(WORD_NS, 'w:id', own);
					node.appendChild(end);
				}
			} else if (!/^(?:drawing|pict|object|AlternateContent)$/.test(node.localName ?? ''))
				visit(node, paragraph);
		}
	};
	visit(document.documentElement);
}
