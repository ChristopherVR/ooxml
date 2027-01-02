// Formulas in the workbook of a copied chart that fetch their result from the web, a service, another
// file or a program: a workbook that somebody else put on the clipboard must not do that when it is
// opened. The cell keeps its value.
import { buildXml, elements, parseXml, type XmlElement } from '../../xml/index';
import { Remover } from '../../xml/remover';
import { withoutReferences } from './private-traces';

const NAMES =
	'(?:IMAGE|WEBSERVICE|RTD|STOCKHISTORY|IMPORT(?:TEXT|CSV)|TRANSLATE|DETECTLANGUAGE|COPILOT|PY|CALL|REGISTER(?:\\.ID)?|DDE|INITIATE|REQUEST|POKE|EXEC(?:UTE)?)';
/** One of them called, or handed to another function by its name. */
const FETCHES = new RegExp(`\\b${NAMES}\\s*\\(|_xleta\\.${NAMES}\\b`, 'iu');
/** More characters than a formula of Excel has, with the names that only its files use. */
const MAX_FORMULA = 65_536;
/** A text, a quoted name, or the columns of a table; alone, the start of one that has no end. */
const PIECE = /"[^"]*"|'[^']*'|\[(?:[^[\]']|'[^]|\[(?:[^[\]']|'[^])*\])*\]|["'[\]]/gu;
/** The same in a pivot table, where an item in brackets can have quotes around it. */
const PIVOT_PIECE = /"[^"]*"|'[^']*'|["']/gu;
/** In a quoted name: a program, a folder, an address or a file. No sheet has the others in its name. */
const QUOTED_PLACE = /[|/\\[\]]|\.(?:xl\w{1,3}|ods)'$/iu;
/** The same without quotes. `program|topic!item` has no other meaning, with spaces or without. */
const PLACE = /\||:\/\/|\\\\|\b[a-z]:\\|\.(?:xl\w{1,3}|ods)\s*!/iu;
/** Before the columns of a table stands its name. */
const NAME_END = /[\p{L}\p{N}_.\\?]/u;
/** What only columns start with, and the workbook itself. */
const NO_BOOK = /^\[(?:[@#[]|0\]$)/u;
/** After the name of a workbook stands that of a sheet, or of something in it. */
const IN_BOOK = /['!\p{L}\p{N}_.\\]/u;

/**
 * Whether `formula` fetches something: by a function, from a program (`program|topic!item`), from
 * another workbook or from an address. What it says in texts, and the names of the columns of a table,
 * do not count. In a pivot table it can only name fields, which are called anything: `isPivot`.
 */
export function fetches(formula: string, isPivot = false): boolean {
	if (formula.length > MAX_FORMULA) return true;
	let rest = '';
	let end = 0;
	for (const { 0: piece, index } of formula.matchAll(isPivot ? PIVOT_PIECE : PIECE)) {
		if (piece.length === 1) return true;
		rest += `${formula.slice(end, index)} `;
		end = index + piece.length;
		if (isPivot || piece.startsWith('"')) continue;
		if (piece.startsWith("'")) {
			if (QUOTED_PLACE.test(piece.replace("'[0]", "'"))) return true;
		} else if (piece !== '[0]' && IN_BOOK.test(formula.charAt(end))) return true;
		else if (!NO_BOOK.test(piece) && !NAME_END.test(formula.charAt(index - 1))) return true;
	}
	rest += formula.slice(end);
	return PLACE.test(rest) || FETCHES.test(rest);
}

/** What only the part about another workbook or a program has, and the list of them. */
const LINK = /<(?:[^\s<>/:]+:)?(?:(?:dde|ole|external)Link|external(?:Book|References?))[\s/>]/iu;
/** The name of an element with a formula, of a cell, a chart or anything else. */
const FORMULA = /^(?:n?f|sqref|definedName)$|formula/iu;
/** Attributes with one: the text of a shape, what a click on it runs, and a field of a pivot table. */
const ATTRIBUTE = /^(?:textlink|macro|formula)$/iu;
/** Whether a part may have any of them. */
const HOLDS_FORMULA = /<(?:[^\s<>/:]+:)?(?:n?f|sqref)[\s>]|formula|definedName|textlink|macro/iu;
const VALUE = `(?:"[^"<]*"|'[^'<]*')`;
/** The same as they stand in the markup: a name, what is before the next tag, and that tag. */
const WRITTEN = new RegExp(
	`<(?:[^\\s<>/:]+:)?(n?f|sqref|[^\\s<>/:]{0,32}formula[^\\s<>/:]{0,32}|definedName)((?:\\s(?:[^<>"']|${VALUE})*)?)>([^<]*)(</)?|\\s(textlink|macro|formula)\\s*=\\s*(${VALUE})`,
	'giu',
);
/** What can be between two letters of a name, for who reads the markup. */
const IN_PIECES = /<!/u;
const ENTITIES: Readonly<Record<string, string>> = {
	...{ quot: '"', apos: "'", amp: '&', lt: '<', gt: '>' },
};
const textOf = (markup: string): string =>
	markup.includes('&')
		? markup
				.split(/(&(?:quot|apos|amp|lt|gt);)/u)
				.map((piece, at) => (at % 2 ? ENTITIES[piece.slice(1, -1)]! : withoutReferences(piece)))
				.join('')
		: markup;

/** Whether a formula in `xml` fetches, or cannot be told without reading the markup. */
function mayFetch(xml: string): boolean {
	if (IN_PIECES.test(xml)) return true;
	for (const [, name, tag = '', text = '', close, attribute, value] of xml.matchAll(WRITTEN)) {
		if (attribute) {
			if (fetches(textOf(value!.slice(1, -1)), /^formula$/iu.test(attribute))) return true;
		} else if (tag.endsWith('/')) continue;
		else if (!close && (/^f$/iu.test(name!) || text.trim())) return true;
		else if (fetches(textOf(text))) return true;
	}
	return false;
}

const isText = ({ nodeType, nodeValue }: Node): boolean =>
	(nodeType === 3 || nodeType === 4) && Boolean(nodeValue?.trim());

/**
 * `xml`, a part of a workbook, without the formulas of cells that fetch something; `undefined` when
 * something else in it does. `count` is told of markup that is about to be read.
 */
export function withoutFetching(xml: string, count: (xml: string) => void): string | undefined {
	if (LINK.test(xml)) return undefined;
	if (!HOLDS_FORMULA.test(xml) || !mayFetch(xml)) return xml;
	count(xml);
	const document = parseXml(xml);
	const all = Array.from(document.getElementsByTagName('*')) as XmlElement[];
	for (const { attributes } of all)
		for (const { localName, value } of Array.from(attributes))
			if (ATTRIBUTE.test(localName) && fetches(value, /^formula$/iu.test(localName)))
				return undefined;
	const formulas = all.filter(({ localName }) => FORMULA.test(localName));
	// Those of a validation or a format hold an `f` in turn, and nothing else; one of a cell is text.
	const isMixed = (formula: XmlElement): boolean =>
		elements(formula).length > 0 &&
		(formula.localName === 'f' || Array.from(formula.childNodes).some(isText));
	if (formulas.some(isMixed)) return undefined;
	const fetching = new Set(
		formulas.filter((formula) => !elements(formula).length && fetches(formula.textContent ?? '')),
	);
	if (!fetching.size) return xml;
	// The other cells of a shared formula only name it.
	const shared = new Set([...fetching].flatMap((formula) => formula.getAttribute('si') || []));
	const remover = new Remover();
	for (const formula of formulas) {
		if (!fetching.has(formula) && !shared.has(formula.getAttribute('si') ?? '')) continue;
		const cell = formula.parentNode as XmlElement;
		if (formula.localName !== 'f' || cell.localName !== 'c') return undefined;
		// It says that the formula is a dynamic array.
		cell.removeAttribute('cm');
		remover.remove(formula);
	}
	return buildXml(document);
}
