// The text of a note, header or footer as a shared type: a paragraph is an element with its
// properties as attributes and its text in it, letter by letter, so what two people type in one
// story is all kept. Writing changes no more than what differs.
import * as Y from 'yjs';
import {
	joined,
	sameValues,
	type Piece,
	type StoryParagraph,
	type StoryPart,
	type Values,
} from './story-model';

type Parent = Y.XmlFragment | Y.XmlElement;

const isElement = (value: unknown): value is Y.XmlElement => value instanceof Y.XmlElement;
const textOf = (element: Y.XmlElement): Y.XmlText[] =>
	element.toArray().filter((child): child is Y.XmlText => child instanceof Y.XmlText);

const stringsOf = (values: object, without?: string): Values =>
	Object.fromEntries(
		Object.entries(values)
			.filter((entry): entry is [string, string] => typeof entry[1] === 'string')
			.filter(([name]) => name !== without)
			.sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)),
	);

function piecesOf(text: Y.XmlText): Piece[] {
	const delta = text.toDelta() as { insert: unknown; attributes?: object }[];
	return delta.flatMap(({ insert, attributes = {} }): Piece[] => {
		if (typeof insert === 'string') return [{ text: insert, format: stringsOf(attributes) }];
		const object = (insert as { object?: unknown } | null)?.object;
		return [{ object: typeof object === 'string' ? object : '' }];
	});
}

/** The parts of `parent` with their elements. Two people can give one id to two new paragraphs. */
function elementsOf(parent: Parent): { element: Y.XmlElement; id: string }[] {
	const seen = new Set<string>();
	return parent
		.toArray()
		.filter(isElement)
		.map((element) => {
			const given: unknown = element.getAttribute('id');
			let id = typeof given === 'string' ? given : '';
			const at = element._item?.id;
			if (id && seen.has(id) && at) id += `-${at.client.toString(36)}-${at.clock.toString(36)}`;
			seen.add(id);
			return { element, id };
		});
}

const readParagraph = ({ element, id }: { element: Y.XmlElement; id: string }): StoryParagraph => ({
	kind: 'paragraph',
	id,
	values: stringsOf(element.getAttributes(), 'id'),
	pieces: joined(textOf(element).flatMap(piecesOf)),
});

export const readStory = (fragment: Y.XmlFragment): StoryPart[] =>
	elementsOf(fragment).map(({ element, id }) =>
		element.nodeName === 'table'
			? {
					kind: 'table',
					id,
					values: stringsOf(element.getAttributes(), 'id'),
					paragraphs: elementsOf(element).map(readParagraph),
				}
			: readParagraph({ element, id }),
	);

function writeValues(element: Y.XmlElement, values: Values): void {
	const now = element.getAttributes();
	for (const [name, value] of Object.entries(values))
		if (now[name] !== value) element.setAttribute(name, value);
	for (const name of Object.keys(now))
		if (name !== 'id' && !Object.hasOwn(values, name)) element.removeAttribute(name);
}

/** One place in a text: a letter, or an object that takes the place of one. */
const lettersOf = (pieces: readonly Piece[]): string[] =>
	pieces.flatMap((piece) => ('text' in piece ? piece.text.split('') : [`\n${piece.object}`]));

const isLow = (letter: string | undefined) =>
	letter?.length === 1 && letter >= '\udc00' && letter <= '\udfff';

function insertPieces(text: Y.XmlText, at: number, pieces: readonly Piece[]): void {
	for (const piece of pieces)
		if ('text' in piece) {
			text.insert(at, piece.text, { ...piece.format });
			at += piece.text.length;
		} else text.insertEmbed(at++, { object: piece.object }, {});
}

/** The part of `pieces` between two places. */
function cut(pieces: readonly Piece[], from: number, to: number): Piece[] {
	let at = 0;
	return pieces.flatMap((piece): Piece[] => {
		const start = at;
		at += 'text' in piece ? piece.text.length : 1;
		if (at <= from || start >= to) return [];
		return 'text' in piece
			? [{ ...piece, text: piece.text.slice(Math.max(0, from - start), to - start) }]
			: [piece];
	});
}

function writeText(text: Y.XmlText, pieces: readonly Piece[]): void {
	const [before, after] = [lettersOf(piecesOf(text)), lettersOf(pieces)];
	let start = 0;
	while (start < before.length && start < after.length && before[start] === after[start]) start++;
	// A letter of two halves is never taken apart: Yjs would keep neither.
	if (start && (isLow(before[start]) || isLow(after[start]))) start--;
	let [end, stop] = [before.length, after.length];
	while (end > start && stop > start && before[end - 1] === after[stop - 1]) {
		end--;
		stop--;
	}
	if (isLow(before[end]) || isLow(after[stop])) {
		end++;
		stop++;
	}
	if (end > start) text.delete(start, end - start);
	if (stop > start) insertPieces(text, start, cut(pieces, start, stop));
	// Where only the format differs now, only that is written.
	let at = 0;
	const now = piecesOf(text);
	for (const piece of pieces) {
		if ('object' in piece) {
			at++;
			continue;
		}
		let place = at;
		at += piece.text.length;
		for (const part of cut(now, place, at)) {
			if ('object' in part) continue;
			const { length } = part.text;
			if (!sameValues(part.format, piece.format)) {
				const change: Record<string, string | null> = {};
				for (const name of Object.keys(part.format)) change[name] = null;
				for (const [name, value] of Object.entries(piece.format))
					if (part.format[name] === value) delete change[name];
					else change[name] = value;
				text.format(place, length, change);
			}
			place += length;
		}
	}
}

function writePart(element: Y.XmlElement, part: StoryPart): void {
	writeValues(element, part.values);
	if (part.kind === 'table') {
		writeParts(element, part.paragraphs);
		return;
	}
	const [first, ...more] = textOf(element);
	if (more.length) for (const text of more) text.delete(0, text.length);
	let text = first;
	if (!text) element.insert(0, [(text = new Y.XmlText())]);
	writeText(text, part.pieces);
}

/** The parts that stay where they are among the others: each of `parts` with its element. */
function kept(parent: Parent, parts: readonly StoryPart[]): Map<Y.XmlElement, number> {
	const places = new Map<string, number[]>();
	const keyOf = (kind: string, id: string) => `${kind} ${id}`;
	parts.forEach(({ kind, id }, index) => {
		const key = keyOf(kind, id);
		places.set(key, [...(places.get(key) ?? []), index]);
	});
	const elements = elementsOf(parent).map(({ element, id }) => {
		const kind = element.nodeName === 'table' ? 'table' : 'paragraph';
		return { element, index: places.get(keyOf(kind, id))?.shift() };
	});
	const stay = new Map<Y.XmlElement, number>();
	// From both ends, so that one that moved is what is written anew, not all that it passed.
	let [low, high] = [-1, parts.length];
	let [first, last] = [0, elements.length - 1];
	for (; first <= last && elements[first]!.index === low + 1; first++)
		stay.set(elements[first]!.element, ++low);
	for (; last >= first && elements[last]!.index === high - 1; last--)
		stay.set(elements[last]!.element, --high);
	for (; first <= last; first++) {
		const { element, index } = elements[first]!;
		if (index === undefined || index <= low || index >= high) continue;
		stay.set(element, index);
		low = index;
	}
	return stay;
}

function writeParts(parent: Parent, parts: readonly StoryPart[]): void {
	const stay = kept(parent, parts);
	const elements = new Map([...stay].map(([element, index]) => [index, element]));
	for (let index = parent.length - 1; index >= 0; index--) {
		const child: unknown = parent.get(index);
		if (!isElement(child) || !stay.has(child)) parent.delete(index, 1);
	}
	parts.forEach((part, index) => {
		let element = elements.get(index);
		if (!element) {
			element = new Y.XmlElement(part.kind);
			parent.insert(index, [element]);
			element.setAttribute('id', part.id);
		}
		writePart(element, part);
	});
}

/** Makes `fragment` hold `story`, as one change of what differs. */
export function writeStory(fragment: Y.XmlFragment, story: readonly StoryPart[]): void {
	fragment.doc!.transact(() => writeParts(fragment, story));
}
