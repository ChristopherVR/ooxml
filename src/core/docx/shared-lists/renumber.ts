// Gives paragraphs of a shared document another list number, wherever the room has them: the text,
// what its elements hold as data (a text box, an earlier format) and the notes, headers and footers.
import * as Y from 'yjs';
import type { SharedList } from '../ui/yjs-shared-list';

/** The list number for a paragraph that has `numId`, written by `id.client` as its `id.clock`th. */
export type Renumber = (numId: string, id: Y.ID) => string;

/** In JSON, where the quotes of a text that says the same are escaped. */
const LISTED = /("numbering":\{(?:"level":\d+,)?"numId":)(\d+)/g;
const inText = (text: string, id: Y.ID, change: Renumber): string =>
	text.replace(LISTED, (_all, head: string, numId: string) => head + change(numId, id));

function inAttribute(value: unknown, id: Y.ID, change: Renumber): unknown {
	if (typeof value === 'string') return inText(value, id, change);
	if (!value || typeof value !== 'object') return value;
	const text = JSON.stringify(value);
	const next = inText(text, id, change);
	return next === text ? value : JSON.parse(next);
}

function inElement(element: Y.XmlElement, change: Renumber): void {
	for (const [name, item] of element._map) {
		if (item.deleted) continue;
		const value: unknown = item.content.getContent().at(-1);
		let next: unknown = value;
		if (name !== 'numId') next = inAttribute(value, item.id, change);
		else if (element.nodeName === 'paragraph' && typeof value === 'number')
			next = Number(change(String(value), item.id));
		// Attributes are typed as text, and hold what the editor's have.
		if (next !== value) element.setAttribute(name, next as string);
	}
}

export function renumber(
	body: Y.XmlFragment,
	stories: readonly SharedList[],
	change: Renumber,
): void {
	const left = [body];
	for (let parent = left.pop(); parent; parent = left.pop())
		for (const child of parent.toArray()) {
			if (!(child instanceof Y.XmlElement)) continue;
			inElement(child, change);
			left.push(child);
		}
	for (const story of stories) story.rewrite((text, id) => inText(text, id, change));
}
