import { LiteElement } from '../xml/lite';
import type { TextRun } from './model-run';
import { getW, isElement, named, WORD_NS, type XmlElement } from './xml';

/** A calculated pagination cache marker, not an authored break. Changed runs invalidate it. */
export function isCachedPageBreak(element: XmlElement): boolean {
	return (
		named(element, 'lastRenderedPageBreak') &&
		!element.childNodes.length &&
		Array.from(element.attributes).every(
			(attribute) => attribute.namespaceURI === 'http://www.w3.org/2000/xmlns/',
		)
	);
}

/** Only ordinary text-wrapping breaks are represented by a model newline. */
export function hasSpecialBreak(element: XmlElement): boolean {
	for (const attribute of Array.from(element.attributes)) {
		if (attribute.namespaceURI === 'http://www.w3.org/2000/xmlns/') continue;
		if (attribute.namespaceURI !== WORD_NS) return true;
		if (attribute.localName === 'type') {
			if (attribute.value !== 'textWrapping') return true;
		} else if (attribute.localName === 'clear') {
			if (attribute.value !== 'none') return true;
		} else return true;
	}
	return false;
}

/** `w:br/@w:type`; absent type defaults to `textWrapping` per the OOXML schema. */
export function classifyBreak(element: XmlElement): 'page' | 'column' | 'textWrapping' {
	const type = getW(element, 'type');
	return type === 'page' || type === 'column' ? type : 'textWrapping';
}

const CLEAR_VALUES = ['none', 'left', 'right', 'all'];

/**
 * `w:br/@w:clear` when it restarts the text past floating objects (`left`, `right` or `all`). The
 * model keeps it (`TextRun.breakClear`) so the writer puts it back.
 */
export function breakClear(element: XmlElement): TextRun['breakClear'] {
	const clear = getW(element, 'clear');
	return clear === 'left' || clear === 'right' || clear === 'all' ? clear : undefined;
}

/**
 * A page or column break, or a line break that restarts the text past floating objects
 * (`w:clear`), with no other attributes. These are modeled explicitly (`TextRun.break`,
 * `TextRun.breakClear`) and are safe to relocate on edit.
 */
export function isModeledBreak(element: XmlElement): boolean {
	const kind = classifyBreak(element);
	if (kind === 'textWrapping' && !breakClear(element)) return false;
	for (const attribute of Array.from(element.attributes)) {
		if (attribute.namespaceURI === 'http://www.w3.org/2000/xmlns/') continue;
		if (attribute.namespaceURI !== WORD_NS) return false;
		if (attribute.localName === 'clear' && CLEAR_VALUES.includes(attribute.value)) continue;
		if (attribute.localName !== 'type') return false;
	}
	return true;
}

/** A drawing run child: a DrawingML or VML drawing, an object, or Word's alternative around one. */
function isDrawing(child: XmlElement): boolean {
	if (named(child, 'drawing') || named(child, 'pict') || named(child, 'object')) return true;
	if (child.localName !== 'AlternateContent') return false;
	const choice = Array.from(child.childNodes)
		.filter(isElement)
		.find((node) => node.localName === 'Choice');
	return Boolean(
		choice &&
		Array.from(choice.childNodes)
			.filter(isElement)
			.some((node) => named(node, 'drawing') || named(node, 'pict') || named(node, 'object')),
	);
}

/**
 * Splits a run that holds a page or column break, or a drawing, next to other content into one run
 * per piece (each keeps the run's `w:rPr`), so the break or drawing is a run of its own as the
 * model expects. Runs with a single content child, field characters or instructions are returned
 * unchanged.
 */
export function splitBreakRun(run: XmlElement): XmlElement[] {
	const children = Array.from(run.childNodes).filter(isElement);
	const content = children.filter(
		(child) => child.localName !== 'rPr' && !isCachedPageBreak(child),
	);
	if (content.length < 2) return [run];
	// A run of several drawings (LibreOffice writes two anchored pictures in one run, 2254) is a
	// run per drawing: the model holds one picture per run, and kept whole the others were lost.
	// A drawing beside text in one run (ONLYOFFICE writes a picture and a space, 4240) is split the
	// same way: the model reads the run as the picture alone, and its text was lost.
	const drawingCount = content.filter(isDrawing).length;
	const drawings = drawingCount > 1 || (drawingCount === 1 && content.length > drawingCount);
	// A field's characters in one run, alone (`<w:fldChar separate/><w:fldChar end/>`, 4305) or with
	// its instruction and result (`begin`, `instrText`, `separate`, `w:t`, `end`: 2276, 2366, 4323):
	// the model holds one per run, and the paragraph could not be edited at all.
	const fieldChars =
		content.some((child) => named(child, 'fldChar')) &&
		content.every((child) =>
			['fldChar', 'instrText', 't', 'tab'].some((name) => named(child, name)),
		);
	const isBreak = (child: XmlElement) =>
		(named(child, 'br') && isModeledBreak(child)) ||
		(drawings && isDrawing(child)) ||
		fieldChars;
	if (!content.some(isBreak)) return [run];
	if (!fieldChars && content.some((child) => named(child, 'fldChar') || named(child, 'instrText')))
		return [run];
	const props = children.find((child) => child.localName === 'rPr');
	const pieces: XmlElement[] = [];
	let segment: XmlElement[] = [];
	const flush = () => {
		if (!segment.length) return;
		if (run instanceof LiteElement) {
			const part = new LiteElement(
				run.tagName,
				run.localName,
				run.namespaceURI,
				run.prefix,
				run.attrs,
			);
			if (props instanceof LiteElement) part.childNodes.push(props);
			for (const child of segment) if (child instanceof LiteElement) part.childNodes.push(child);
			pieces.push(part.asElement());
		} else {
			const piece = run.cloneNode(false) as XmlElement;
			if (props) piece.appendChild(props.cloneNode(true));
			for (const child of segment) piece.appendChild(child.cloneNode(true));
			pieces.push(piece);
		}
		segment = [];
	};
	for (const child of content) {
		if (isBreak(child)) flush();
		segment.push(child);
		if (isBreak(child)) flush();
	}
	flush();
	return pieces;
}

/**
 * A run holding `element` and nothing else, for run content written straight under a paragraph.
 * The schema puts `w:br` inside `w:r`, but some producers write it as a child of `w:p`, and Word
 * still breaks the line (or the page) there, as it does for the same break inside a run.
 */
export function wrapInRun(element: XmlElement): XmlElement {
	const tagName = element.prefix ? `${element.prefix}:r` : 'r';
	if (element instanceof LiteElement) {
		const run = new LiteElement(tagName, 'r', element.namespaceURI, element.prefix);
		run.childNodes.push(element);
		return run.asElement();
	}
	const run = element.ownerDocument.createElementNS(element.namespaceURI, tagName);
	run.appendChild(element.cloneNode(true));
	return run;
}
