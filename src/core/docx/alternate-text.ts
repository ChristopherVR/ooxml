// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Emoji Word writes as `mc:AlternateContent`: `w16se:symEx` in the `mc:Choice`, the character
// itself as `w:t` in the `mc:Fallback`. This editor understands no `w16se` choice, so, as markup
// compatibility asks, it reads the fallback text; the writer puts each such element back where its
// text is still unchanged, also when text beside it in the same `w:r` is edited.
import { NS } from '../xml/namespaces';
import { isElement, named, textContent, type XmlElement } from './xml';

/** The `w16se` (symbol extensions) namespace of the choice Word writes for an emoji. */
export const W16SE_NS = 'http://schemas.microsoft.com/office/word/2015/wordml/symex';

const elementChildren = (element: XmlElement) => Array.from(element.childNodes).filter(isElement);
const inMc = (element: XmlElement, local: string) =>
	element.localName === local && element.namespaceURI === NS.mc;

/**
 * The `w:t` elements of an `mc:AlternateContent` whose choices are only `w16se:symEx` and whose
 * fallback is only `w:t`, as Word writes an emoji; `undefined` for any other alternate content.
 */
export function alternateFallbackText(element: XmlElement): XmlElement[] | undefined {
	if (!inMc(element, 'AlternateContent')) return undefined;
	const parts = elementChildren(element);
	const choices = parts.filter((part) => inMc(part, 'Choice'));
	const fallbacks = parts.filter((part) => inMc(part, 'Fallback'));
	if (!choices.length || fallbacks.length !== 1 || choices.length + 1 !== parts.length)
		return undefined;
	for (const choice of choices) {
		const symbols = elementChildren(choice);
		if (
			!symbols.length ||
			!symbols.every((symbol) => symbol.localName === 'symEx' && symbol.namespaceURI === W16SE_NS)
		)
			return undefined;
	}
	const texts = elementChildren(fallbacks[0]!);
	return texts.length && texts.every((text) => named(text, 't')) ? texts : undefined;
}

/** A piece of a source run's content: an emoji's alternate content, or plain text. */
interface Piece {
	readonly text: string;
	readonly alternate?: XmlElement;
}

/** The run's content as pieces, `undefined` unless it is text and emoji alternates only. */
function pieces(run: XmlElement): Piece[] | undefined {
	const out: Piece[] = [];
	for (const child of elementChildren(run)) {
		if (named(child, 'rPr')) continue;
		const fallback = alternateFallbackText(child);
		if (fallback)
			out.push({ text: fallback.map((part) => textContent(part)).join(''), alternate: child });
		else if (named(child, 't')) out.push({ text: textContent(child) });
		else return undefined;
	}
	return out.some((piece) => piece.alternate) ? out : undefined;
}

/** The emoji alternates kept for the new text of a run, and where each one starts in it. */
export interface KeptAlternate {
	readonly element: XmlElement;
	readonly start: number;
	readonly end: number;
}

/** Where `needle` occurs in `text`, without overlaps. */
function occurrences(text: string, needle: string): number[] {
	const out: number[] = [];
	for (let at = text.indexOf(needle); at >= 0; at = text.indexOf(needle, at + needle.length))
		out.push(at);
	return out;
}

/**
 * The source run's emoji alternates whose text `text` still holds, and where. An emoji whose
 * character occurs as often in the new text as in the old keeps its alternate at the same
 * occurrence (the second 😊 stays the second 😊), whatever was edited around it. When the count
 * changed (an equal emoji typed or deleted), which one is which is ambiguous: only an alternate
 * inside the text the edit left unchanged at the start or end of the run is kept. An emoji edited
 * away is written as the new text (`w:t`). `undefined` when the run holds no such alternate, or
 * anything besides text and alternates.
 */
export function keptAlternates(run: XmlElement, text: string): KeptAlternate[] | undefined {
	const source = pieces(run);
	if (!source) return undefined;
	const before = source.map((piece) => piece.text).join('');
	// The longest unchanged start and end, not overlapping, in UTF-16 units.
	let prefix = 0;
	const most = Math.min(before.length, text.length);
	while (prefix < most && before[prefix] === text[prefix]) prefix++;
	let suffix = 0;
	while (
		suffix < most - prefix &&
		before[before.length - 1 - suffix] === text[text.length - 1 - suffix]
	)
		suffix++;
	const kept: KeptAlternate[] = [];
	let at = 0;
	for (const piece of source) {
		const start = at;
		const end = (at += piece.text.length);
		if (!piece.alternate || !piece.text) continue;
		const old = occurrences(before, piece.text);
		const now = occurrences(text, piece.text);
		const index = old.indexOf(start);
		let position: number | undefined;
		if (old.length === now.length && index >= 0) position = now[index];
		else if (end <= prefix) position = start;
		else if (start >= before.length - suffix) position = start + text.length - before.length;
		if (position === undefined) continue;
		const previous = kept.at(-1);
		if (previous && position < previous.end) continue;
		kept.push({ element: piece.alternate, start: position, end: position + piece.text.length });
	}
	return kept;
}
