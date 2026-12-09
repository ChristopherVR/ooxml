/**
 * Keeps the source bytes of what a part's writer left as it was. Headers, footers and the notes
 * parts are parsed, patched and serialised whole: a letter typed into one footnote wrote every
 * other note, and every other paragraph of a header, the way the serialiser writes them (a byte
 * order mark dropped, `<w:b />` as `<w:b/>`, `&#xA;` as `&#10;`). Here the written part is laid
 * over the source: an element that reads the same in both keeps its source bytes, and an element
 * that differs only inside (the root, a note, a control, a paragraph, a run) is walked into, so
 * only what changed takes the written markup.
 */
import { parseLiteDocument } from '../xml/lite-doc';
import { serializeLiteElement, type LiteElement } from '../xml/lite-node';
import { sourceOffsets, type SourceOffsets } from '../xml/source-offsets';

/**
 * How many levels under the root are walked into: a paragraph of a page number control in a footer
 * (`w:ftr/w:sdt/w:sdtContent/w:p`), its runs and their properties.
 */
const DEPTH = 6;

interface Parsed {
	text: string;
	root: LiteElement;
	/** Parser offsets mapped to the part's (a byte order mark and CR LF line ends dropped). */
	at: SourceOffsets;
}

function parse(text: string): Parsed | undefined {
	try {
		const document = parseLiteDocument(text, { label: 'DOCX', recordSpans: true });
		const root = document.documentElement;
		if (root.sourceStart === undefined || root.innerStart === undefined) return undefined;
		// Offsets are into the parser's text, which reads line ends as line feeds.
		const at = sourceOffsets(text, document.source);
		return at && { text, root, at };
	} catch {
		return undefined;
	}
}

const elementsOf = (element: LiteElement) =>
	element.childNodes.filter((child): child is LiteElement => typeof child !== 'string');
const textsOf = (element: LiteElement) =>
	element.childNodes.filter((child): child is string => typeof child === 'string');

/** Same name, same attributes in the same order, same text between the same number of elements. */
function sameShell(a: LiteElement, b: LiteElement): boolean {
	return (
		a.tagName === b.tagName &&
		a.namespaceURI === b.namespaceURI &&
		a.attrs.length === b.attrs.length &&
		a.attrs.every((value, at) => value === b.attrs[at]) &&
		a.innerStart !== undefined &&
		b.innerStart !== undefined &&
		elementsOf(a).length === elementsOf(b).length &&
		JSON.stringify(textsOf(a)) === JSON.stringify(textsOf(b))
	);
}

/** Pushes to `out` the markup of `to` (written) laid over `from` (its source element). */
function overlay(
	source: Parsed,
	written: Parsed,
	from: LiteElement,
	to: LiteElement,
	depth: number,
	out: string[],
): void {
	const own = (element: LiteElement, parsed: Parsed) =>
		parsed.text.slice(parsed.at.start(element.sourceStart!), parsed.at.end(element.sourceEnd!));
	if (serializeLiteElement(from) === serializeLiteElement(to)) {
		out.push(own(from, source));
		return;
	}
	if (depth > DEPTH || !sameShell(from, to)) {
		out.push(own(to, written));
		return;
	}
	// The start tag and the markup between the children as the source has them.
	let cursor = source.at.start(from.sourceStart!);
	const theirs = elementsOf(to);
	elementsOf(from).forEach((child, at) => {
		out.push(source.text.slice(cursor, source.at.start(child.sourceStart!)));
		overlay(source, written, child, theirs[at]!, depth + 1, out);
		cursor = source.at.end(child.sourceEnd!);
	});
	out.push(source.text.slice(cursor, source.at.end(from.sourceEnd!)));
}

/**
 * `written` (a part as the writer serialised it) with the source bytes of every element it left
 * as `source` has it; `written` itself when the two parts do not line up (another root, other
 * namespace declarations, elements added or removed under the root).
 */
export function keepUntouchedMarkup(source: string, written: string): string {
	if (source === written) return written;
	const before = parse(source);
	const after = parse(written);
	if (!before || !after || !sameShell(before.root, after.root)) return written;
	const out: string[] = [before.text.slice(0, before.at.start(before.root.sourceStart!))];
	overlay(before, after, before.root, after.root, 0, out);
	out.push(before.text.slice(before.at.end(before.root.sourceEnd!)));
	const merged = out.join('');
	// What the writer meant, whatever the bytes: the merged part must read as the written one.
	const check = parse(merged);
	return check && serializeLiteElement(check.root) === serializeLiteElement(after.root)
		? merged
		: written;
}

/**
 * `keepUntouchedMarkup` for one element of a part: `source` and `written` are the element's markup
 * in a part that `before` and `after` complete (the root and body start and end tags), which
 * gives both the same namespace declarations. Returns the merged element markup.
 */
export function keepUntouchedElement(
	source: string,
	written: string,
	before: string,
	after: string,
): string {
	if (source === written) return written;
	const merged = keepUntouchedMarkup(before + source + after, before + written + after);
	return merged.startsWith(before) && merged.endsWith(after)
		? merged.slice(before.length, merged.length - after.length)
		: written;
}
