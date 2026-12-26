// The text of a note, header or footer as a shared type: a paragraph is an element with its
// properties as attributes and its text in it, letter by letter, so what two people type in one
// story is all kept. Writing changes no more than what differs.
import * as Y from 'yjs';
import { lettersOf, textEdits } from './story-text';
import {
	byName,
	joined,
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
			.filter(([name, value]) => typeof value === 'string' && name !== without)
			.sort(byName),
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
			const { client, clock } = element._item!.id;
			const own = `-${client.toString(36)}-${clock.toString(36)}`;
			let id = typeof given === 'string' ? given : '';
			// Undoing a new paragraph leaves what others wrote in it, without its id.
			if (given === undefined) id = `story${own}`;
			else if (id && seen.has(id)) id += own;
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

const sizeOf = (piece: Piece): number => ('text' in piece ? piece.text.length : 1);

/** The part of `pieces` between two places. */
function cut(pieces: readonly Piece[], from: number, to: number): Piece[] {
	let at = 0;
	return pieces.flatMap((piece): Piece[] => {
		const start = at;
		at += sizeOf(piece);
		if (at <= from || start >= to) return [];
		return 'text' in piece
			? [{ ...piece, text: piece.text.slice(Math.max(0, from - start), to - start) }]
			: [piece];
	});
}

/** Gives `text`, which says what `pieces` do, their formats where it has others. */
function writeFormats(text: Y.XmlText, pieces: readonly Piece[]): void {
	const now = piecesOf(text);
	let [at, index, used] = [0, 0, 0];
	for (const piece of pieces)
		for (let left = sizeOf(piece); left > 0;) {
			const old = now[index]!;
			const length = Math.min(left, sizeOf(old) - used);
			if ('text' in piece && 'text' in old) {
				const change: Record<string, string | null> = {};
				for (const name of Object.keys({ ...old.format, ...piece.format }))
					if (old.format[name] !== piece.format[name]) change[name] = piece.format[name] ?? null;
				if (Object.keys(change).length) text.format(at, length, change);
			}
			at += length;
			left -= length;
			used += length;
			if (used < sizeOf(old)) continue;
			index++;
			used = 0;
		}
}

function writeText(text: Y.XmlText, pieces: readonly Piece[], anchor: number): void {
	const edits = textEdits(lettersOf(piecesOf(text)), lettersOf(pieces), anchor);
	// The last first, so that the places before it stay what they are.
	for (const { from, to, start, stop } of edits.reverse()) {
		if (to > from) text.delete(from, to - from);
		let at = from;
		for (const piece of cut(pieces, start, stop)) {
			if ('text' in piece) text.insert(at, piece.text, { ...piece.format });
			else text.insertEmbed(at, { object: piece.object }, {});
			at += sizeOf(piece);
		}
	}
	writeFormats(text, pieces);
}

function writePart(element: Y.XmlElement, part: StoryPart, anchor: number): void {
	writeValues(element, part.values);
	if (part.kind === 'table') {
		writeParts(element, part.paragraphs, anchor);
		return;
	}
	const [first, ...more] = textOf(element);
	for (const other of more) other.delete(0, other.length);
	const text = first ?? new Y.XmlText();
	if (!first) element.insert(0, [text]);
	writeText(text, part.pieces, anchor);
}

const keyOf = (kind: string, id = '') => `\n${kind} ${id}`;

function writeParts(parent: Parent, parts: readonly StoryPart[], anchor: number): void {
	const ids = new Map<unknown, string>(elementsOf(parent).map(({ element, id }) => [element, id]));
	const now = parent
		.toArray()
		.map((child) =>
			isElement(child)
				? keyOf(child.nodeName === 'table' ? 'table' : 'paragraph', ids.get(child))
				: keyOf(''),
		);
	const wanted = parts.map(({ kind, id }) => keyOf(kind, id));
	// What is in both stays, so that nothing is lost that others write in it.
	for (const { from, to, start, stop } of textEdits(now, wanted, 1).reverse()) {
		if (to > from) parent.delete(from, to - from);
		const added = parts.slice(start, stop).map(({ kind, id }) => {
			const element = new Y.XmlElement(kind);
			element.setAttribute('id', id);
			return element;
		});
		if (added.length) parent.insert(from, added);
	}
	parent
		.toArray()
		.forEach((child, index) => writePart(child as Y.XmlElement, parts[index]!, anchor));
}

/**
 * Text of this length between two changes of one edit stays where it is. Less is taken for letters
 * that the new text happens to share with the old: a word typed in place of another is all new.
 */
const EDIT_ANCHOR = 8;

/**
 * Makes `fragment` hold `story`, as one change of what differs. `anchor`: how much text that is in
 * both counts as the same text, 1 where several edits lie between the two.
 */
export function writeStory(
	fragment: Y.XmlFragment,
	story: readonly StoryPart[],
	anchor = EDIT_ANCHOR,
): void {
	fragment.doc!.transact(() => writeParts(fragment, story, anchor));
}
