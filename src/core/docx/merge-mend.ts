import { allElements } from '../opc/merge-refs';
import { elements } from '../xml/xml';
import { word } from './merge-options';

const get = (node: Element, name: string) =>
	node.getAttributeNS(node.namespaceURI, name) ?? undefined;
const named = (root: Element, names: readonly string[]) =>
	allElements(root).filter((node) => word(node) && names.includes(node.localName));

const PAIRED = /^(bookmark|commentRange)(Start|End)$/u;
const CONTAINERS = new Set(['tc', 'hdr', 'ftr', 'footnote', 'endnote', 'comment', 'txbxContent']);

/**
 * Mends what taking paragraphs from both versions can leave: half of a bookmark or of the range of a
 * comment, a range without its comment, and a cell without the paragraph it has to end with.
 */
export function mendText(root: Element): void {
	const marks = named(root, [
		'bookmarkStart',
		'bookmarkEnd',
		'commentRangeStart',
		'commentRangeEnd',
	]);
	const halves = new Map<string, Element[]>();
	for (const mark of marks) {
		const key = `${PAIRED.exec(mark.localName)![1]} ${get(mark, 'id')}`;
		halves.set(key, [...(halves.get(key) ?? []), mark]);
	}
	const comments = new Set(named(root, ['commentReference']).map((node) => get(node, 'id')));
	for (const [key, own] of halves) {
		const [mark] = own;
		if (key.startsWith('comment') && !comments.has(get(mark!, 'id'))) {
			for (const half of own) half.parentNode!.removeChild(half);
			continue;
		}
		if (own.length !== 1) continue;
		if (mark!.localName === 'bookmarkStart') {
			// Something may refer to the name: the bookmark stays, at its start.
			const end = root.ownerDocument.createElementNS(
				mark!.namespaceURI,
				mark!.tagName.replace('Start', 'End'),
			);
			end.setAttributeNS(
				mark!.namespaceURI,
				mark!.getAttributeNodeNS(mark!.namespaceURI, 'id')!.name,
				key.slice(key.indexOf(' ') + 1),
			);
			mark!.parentNode!.insertBefore(end, mark!.nextSibling);
		} else mark!.parentNode!.removeChild(mark!);
	}
	for (const node of allElements(root)) {
		if (!word(node) || !CONTAINERS.has(node.localName)) continue;
		const blocks = elements(node).filter(
			({ localName }) => !/^bookmark|^comment|Pr$/u.test(localName),
		);
		if (blocks.length && (node.localName !== 'tc' || blocks.at(-1)!.localName !== 'tbl')) continue;
		const prefix = node.tagName.slice(0, node.tagName.lastIndexOf(':') + 1);
		node.appendChild(root.ownerDocument.createElementNS(node.namespaceURI, `${prefix}p`));
	}
}
