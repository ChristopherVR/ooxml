// Formulas in the workbook of a copied chart that fetch their result from the web, a service or a
// program: a workbook that somebody else put on the clipboard must not do that when it is opened. The
// cell keeps its value.
import { buildXml, elements, parseXml, type XmlElement } from '../../xml/index';
import { Remover } from '../../xml/remover';
import { withoutReferences } from './private-traces';

const NAMES =
	'(?:IMAGE|WEBSERVICE|RTD|STOCKHISTORY|IMPORT(?:TEXT|CSV)|TRANSLATE|DETECTLANGUAGE|COPILOT|PY|CALL|REGISTER(?:\\.ID)?)';
/** One of them called, or handed to another function by its name. */
const FETCHES = new RegExp(`\\b${NAMES}\\s*\\(|_xleta\\.${NAMES}\\b`, 'iu');
/** Whether a part may have an element with a formula, of a cell or of anything else. */
const HOLDS_FORMULA = /<(?:[^\s<>/:]+:)?f[\s>]|formula|definedName/iu;
/** The name of one. */
const FORMULA = /^f$|formula|^definedName$/iu;
/** What can be between two letters of a name, for who reads the markup. */
const IN_PIECES = /<!(?:--|\[CDATA)/u;

/**
 * `xml`, a part of a workbook, without the formulas of cells that fetch something; `undefined` when
 * something else in it does. `count` is told of markup that is about to be read.
 */
export function withoutFetching(xml: string, count: (xml: string) => void): string | undefined {
	if (!HOLDS_FORMULA.test(xml)) return xml;
	if (!FETCHES.test(withoutReferences(xml)) && !IN_PIECES.test(xml)) return xml;
	count(xml);
	const document = parseXml(xml);
	const formulas = (Array.from(document.getElementsByTagName('*')) as XmlElement[]).filter(
		({ localName }) => FORMULA.test(localName),
	);
	// Those of a validation or a format hold an `f` in turn; one of a cell is text.
	if (formulas.some((formula) => formula.localName === 'f' && elements(formula).length))
		return undefined;
	const fetching = new Set(
		formulas.filter(
			(formula) => !elements(formula).length && FETCHES.test(formula.textContent ?? ''),
		),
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
