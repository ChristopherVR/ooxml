// Run content Word stores as elements rather than text: symbols (`w:sym`), positional tabs
// (`w:ptab`) and soft and non-breaking hyphens. The model keeps each as a character in the run's
// text, with the symbol and positional tab on the run, so the writer can restore the elements.
import {
	isStPTabAlignment,
	isStPTabLeader,
	isStPTabRelativeTo,
} from './generated/wml-simple-types';
import type { TextRun } from './model';
import { sliceRunText } from './literal-soft-hyphens';
import { isWordSymbolFont } from '../text/symbol-font-names';
import { getW, makeW, named, textContent, type XmlDocument, type XmlElement } from './xml';

export const SOFT_HYPHEN = '\u00AD';
export const NON_BREAKING_HYPHEN = '\u2011';

/**
 * The character a symbol shows: Word codes symbol-font characters from U+F000 (`F0FE`), and a
 * code below U+0100 in a symbol font Word has means the same glyph. In any other font (`font`
 * named and not one of those, such as Calibri) the code is the Unicode character: `00A7` is `§`.
 * A font only named like a symbol font is no exception: Word 16 draws `006F` in ZapfDingbats, which
 * it lacks, as the letter o of the face it puts in its place (#734). Empty for a code that is not a
 * character (beyond U+10FFFF, or half of a surrogate pair).
 */
export function symbolCharacter(char: string, font?: string): string {
	const code = /^[0-9a-f]{1,6}$/i.test(char) ? Number.parseInt(char, 16) : Number.NaN;
	if (!Number.isInteger(code) || code > 0x10ffff || (code >= 0xd800 && code <= 0xdfff)) return '';
	const symbolFont = !font || isWordSymbolFont(font);
	return String.fromCodePoint(code < 0x100 && symbolFont ? 0xf000 + code : code);
}

/** Whether a run's text is only its symbol, so the whole run is drawn in the symbol's font. */
export function symbolOnly(run: TextRun): boolean {
	const symbol = run.symbol && symbolCharacter(run.symbol.char, run.symbol.font);
	return Boolean(symbol && run.text && [...run.text].every((character) => character === symbol));
}

/**
 * The run split into stretches of its symbol characters and of other text, so each stretch of
 * symbols can be drawn in the symbol's font and the text in the run's own.
 */
export function symbolSegments(run: TextRun): TextRun[] {
	// Symbols told apart by their characters stay drawn right once the run's text is edited.
	const byCharacter = !run.symbol ? symbolsByCharacter(run.symbols) : undefined;
	if (byCharacter) {
		const segments: TextRun[] = [];
		let start = 0;
		let piece: NonNullable<TextRun['symbol']> | null | undefined;
		const flush = (end: number) => {
			if (end <= start) return;
			const part = sliceRunText(run, start, end);
			delete part.symbols;
			delete part.symbol;
			if (piece) part.symbol = piece;
			segments.push(part);
			start = end;
		};
		let at = 0;
		for (const character of run.text) {
			const symbol = byCharacter.get(character) ?? null;
			if (at > start && (symbol !== piece || symbol)) flush(at);
			piece = symbol;
			at += character.length;
		}
		flush(at);
		return segments.length ? segments : [run];
	}
	if (run.symbols?.length) {
		const segments: TextRun[] = [];
		let cursor = 0;
		for (const entry of run.symbols) {
			if (entry.offset > cursor) {
				const textPart = sliceRunText(run, cursor, entry.offset);
				delete textPart.symbols;
				delete textPart.symbol;
				segments.push(textPart);
			}
			const symPart = sliceRunText(run, entry.offset, entry.offset + entry.length);
			delete symPart.symbols;
			symPart.symbol = { font: entry.font, char: entry.char };
			segments.push(symPart);
			cursor = entry.offset + entry.length;
		}
		if (cursor < run.text.length) {
			const tail = sliceRunText(run, cursor);
			delete tail.symbols;
			delete tail.symbol;
			segments.push(tail);
		}
		return segments;
	}
	const symbol = run.symbol && symbolCharacter(run.symbol.char, run.symbol.font);
	if (!symbol || symbolOnly(run) || !run.text.includes(symbol)) return [run];
	const segments: TextRun[] = [];
	let piece = '';
	let start = 0;
	let symbols = false;
	for (const character of run.text) {
		const isSymbol = character === symbol;
		if (piece && isSymbol !== symbols) {
			segments.push(sliceRunText(run, start, start + piece.length));
			start += piece.length;
			piece = '';
		}
		piece += character;
		symbols = isSymbol;
	}
	if (piece) segments.push(sliceRunText(run, start));
	return segments;
}

/**
 * Whether a symbol's character is one a symbol font's code maps to (U+F000 to U+F0FF), which is
 * what Word writes for a character inserted from a symbol font, and ordinary text does not hold.
 */
const isSymbolFontCharacter = (character: string): boolean => /^[\uF000-\uF0FF]$/.test(character);

/**
 * The one symbol a run's content shows; `null` when it holds different or unreadable symbols, or
 * one the run's text could not be told apart from. The model keeps a symbol as its character in
 * the run's text, written back as `w:sym` wherever it occurs, so that character must be a symbol
 * font's code that the run's own text does not use (an en dash coded `2013` in Symbol would also
 * turn the run's ordinary en dashes into symbols). In a text font (Calibri `00A7`) the code is the
 * Unicode character, which looks the same written as a symbol or as text.
 */
export function runSymbol(content: readonly XmlElement[]): TextRun['symbol'] | null | undefined {
	let found: TextRun['symbol'];
	for (const child of content) {
		if (!named(child, 'sym')) continue;
		const symbol = { font: getW(child, 'font') ?? '', char: getW(child, 'char') ?? '' };
		const shown = symbolCharacter(symbol.char, symbol.font);
		const textFont = symbol.font !== '' && !isWordSymbolFont(symbol.font);
		if (!shown || (!textFont && !isSymbolFontCharacter(shown))) return null;
		if (found && (found.font !== symbol.font || found.char !== symbol.char)) return null;
		found = symbol;
	}
	const character = found && symbolCharacter(found.char, found.font);
	if (
		character &&
		content.some(
			(child) =>
				(named(child, 't') || named(child, 'delText')) && child.textContent?.includes(character),
		)
	)
		return null;
	return found;
}

/** Per-offset `w:sym` entries in `content` when a run holds multiple or mixed symbols (#607). */
export function runSymbols(
	content: readonly XmlElement[],
): NonNullable<TextRun['symbols']> | undefined {
	const entries: { offset: number; length: number; font: string; char: string }[] = [];
	let offset = 0;
	for (const child of content) {
		const part = runContentText(child) ?? '';
		if (named(child, 'sym') && part.length > 0) {
			const font = getW(child, 'font') ?? '';
			const char = getW(child, 'char') ?? '';
			if (font && char) entries.push({ offset, length: part.length, font, char });
		}
		offset += part.length;
	}
	return entries.length ? entries : undefined;
}

/**
 * The symbol each character stands for, from a run's per-offset symbols (a run Word wrote with
 * several different `w:sym`); `undefined` when one character would stand for two different
 * symbols or a symbol's character is not one only a symbol could show (see `runSymbol`). Keyed
 * by character, it still holds once text is typed into or cut out of the run.
 */
export function symbolsByCharacter(
	symbols: TextRun['symbols'],
): Map<string, NonNullable<TextRun['symbol']>> | undefined {
	if (!symbols?.length) return undefined;
	const map = new Map<string, NonNullable<TextRun['symbol']>>();
	for (const { font, char } of symbols) {
		const shown = symbolCharacter(char, font);
		const textFont = font !== '' && !isWordSymbolFont(font);
		if (!shown || (!textFont && !isSymbolFontCharacter(shown))) return undefined;
		const known = map.get(shown);
		if (known && (known.font !== font || known.char !== char)) return undefined;
		map.set(shown, { font, char });
	}
	return map;
}

/**
 * Whether a run whose `w:sym` differ (so `runSymbol` gives `null`) can still be written back:
 * each symbol is readable, one character stands for one symbol, and the run's own text holds
 * none of those characters, so every one of them in the model's text is a symbol.
 */
export function distinctRunSymbols(content: readonly XmlElement[]): boolean {
	const symbols = content.filter((child) => named(child, 'sym'));
	const entries = symbols.map((child) => ({
		font: getW(child, 'font') ?? '',
		char: getW(child, 'char') ?? '',
	}));
	if (!entries.length || entries.some((entry) => !entry.font || !entry.char)) return false;
	const map = symbolsByCharacter(
		entries.map((entry) => ({ ...entry, offset: 0, length: 1 })),
	);
	if (!map) return false;
	return !content.some(
		(child) =>
			(named(child, 't') || named(child, 'delText')) &&
			[...map.keys()].some((character) => child.textContent?.includes(character)),
	);
}

/** A run's positional tab; `null` when it mixes positional tabs of different kinds or with tabs. */
export function runPositionalTab(
	content: readonly XmlElement[],
): TextRun['positionalTab'] | null | undefined {
	let found: TextRun['positionalTab'];
	let ordinary = false;
	for (const child of content) {
		if (named(child, 'tab')) ordinary = true;
		if (!named(child, 'ptab')) continue;
		const alignment = getW(child, 'alignment');
		const relativeTo = getW(child, 'relativeTo');
		const leader = getW(child, 'leader');
		if (
			!isStPTabAlignment(alignment) ||
			!isStPTabRelativeTo(relativeTo) ||
			(leader !== undefined && !isStPTabLeader(leader))
		)
			return null;
		const tab = { alignment, relativeTo, ...(leader !== undefined && { leader }) };
		if (found && JSON.stringify(found) !== JSON.stringify(tab)) return null;
		found = tab;
	}
	return found && ordinary ? null : found;
}

/** The text a run's special-character element stands for, or undefined for other content. */
export function specialCharacterText(child: XmlElement): string | undefined {
	if (named(child, 'sym')) return symbolCharacter(getW(child, 'char') ?? '', getW(child, 'font'));
	if (named(child, 'ptab')) return '\t';
	if (named(child, 'softHyphen')) return SOFT_HYPHEN;
	if (named(child, 'noBreakHyphen')) return NON_BREAKING_HYPHEN;
	return undefined;
}

/**
 * The text of a `w:t` or `w:delText` as Word lays it out. A raw line feed, carriage return or tab
 * in the element's text is neither a break nor a tab stop: Word draws each as one space, and a
 * carriage return followed by a line feed as a single space. Breaks and tabs are run elements of
 * their own (`w:br`, `w:cr`, `w:tab`).
 */
export function literalRunText(child: XmlElement): string {
	return textContent(child).replace(/\r\n|[\t\n\r]/g, ' ');
}

/** Plain text represented by one Word run child, excluding field instructions and drawings. */
export function runContentText(child: XmlElement): string | undefined {
	if (named(child, 't') || named(child, 'delText')) return literalRunText(child);
	if (named(child, 'tab')) return '\t';
	if (named(child, 'br') || named(child, 'cr')) return '\n';
	return specialCharacterText(child);
}

/** Read text together with the origin of U+00AD. Word displays literal U+00AD as a hyphen. */
export function runTextAndHyphens(
	content: readonly XmlElement[],
): Pick<TextRun, 'text' | 'literalSoftHyphens'> {
	let text = '';
	let count = 0;
	const literal: number[] = [];
	for (const child of content) {
		const part = runContentText(child) ?? '';
		text += part;
		for (let at = part.indexOf(SOFT_HYPHEN); at !== -1; at = part.indexOf(SOFT_HYPHEN, at + 1)) {
			if (named(child, 't') || named(child, 'delText')) literal.push(count);
			count++;
		}
	}
	return {
		text,
		...(literal.length ? { literalSoftHyphens: literal.length === count ? true : literal } : {}),
	};
}

function element(doc: XmlDocument, local: string, attributes: Record<string, string | undefined>) {
	const node = makeW(doc, local);
	for (const [name, value] of Object.entries(attributes))
		if (value !== undefined) node.setAttributeNS(node.namespaceURI, `w:${name}`, value);
	return node;
}

/**
 * The element for one character of a run's text that Word stores as an element, or undefined for
 * ordinary text: tabs become `w:ptab` when the run's tabs are positional.
 */
export function specialCharacterElement(
	doc: XmlDocument,
	run: TextRun,
	character: string,
): XmlElement | undefined {
	if (character === '\t' && run.positionalTab) {
		const { relativeTo, alignment, leader } = run.positionalTab;
		return element(doc, 'ptab', { relativeTo, alignment, leader });
	}
	if (character === SOFT_HYPHEN) return makeW(doc, 'softHyphen');
	if (character === NON_BREAKING_HYPHEN) return makeW(doc, 'noBreakHyphen');
	if (run.symbol && character === symbolCharacter(run.symbol.char, run.symbol.font))
		return element(doc, 'sym', { font: run.symbol.font, char: run.symbol.char });
	const symbol = !run.symbol ? symbolsByCharacter(run.symbols)?.get(character) : undefined;
	if (symbol) return element(doc, 'sym', { font: symbol.font, char: symbol.char });
	return undefined;
}
