import type { TextRun } from './model';
import { buildXml, isElement, parseXml, type XmlDocument, type XmlElement } from './xml';
import { parseOnOff } from './simple-types';

const MATH_NAMESPACES = new Set([
	'http://schemas.openxmlformats.org/officeDocument/2006/math',
	'http://purl.oclc.org/ooxml/officeDocument/math',
]);
const MATH_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

export type MathDisplayAlignment = 'left' | 'center' | 'right';

function mathChild(parent: XmlElement | undefined, localName: string): XmlElement | undefined {
	return Array.from(parent?.childNodes ?? []).find(
		(node): node is XmlElement =>
			isElement(node) &&
			MATH_NAMESPACES.has(node.namespaceURI ?? '') &&
			node.localName === localName,
	);
}

function mathValue(element: XmlElement | undefined): string | null | undefined {
	return element?.getAttributeNS(element.namespaceURI, 'val');
}

function mathAlignment(value: string | null | undefined): MathDisplayAlignment | undefined {
	if (value === 'left' || value === 'right' || value === 'center') return value;
	if (value === 'centerGroup') return 'center';
	return undefined;
}

/** Display layout defaults from `word/settings.xml`. False uses the containing paragraph. */
export function readMathDisplayAlignment(
	root: XmlElement,
): MathDisplayAlignment | false | undefined {
	const settings = mathChild(root, 'mathPr');
	if (!settings) return undefined;
	if (parseOnOff(mathValue(mathChild(settings, 'dispDef'))) === false) return false;
	return mathAlignment(mathValue(mathChild(settings, 'defJc')));
}

/**
 * A Word math zone without surrounding text uses its own display paragraph settings. A space or
 * tab beside it is text: Word keeps such a zone inline, at the paragraph's alignment and the
 * inline size, as it does once a space is typed after a display equation.
 */
export function standaloneMathAlignment(
	runs: readonly TextRun[],
	defaults: MathDisplayAlignment | false | undefined,
): MathDisplayAlignment | undefined {
	const equation = runs.find((run) => run.equation)?.equation;
	if (
		!equation ||
		runs.some(
			(run) =>
				!run.equation &&
				(run.text || run.image || run.ruby || run.symbol || run.break || run.noteReference),
		)
	)
		return undefined;
	if (equation.display) {
		try {
			const { documentElement } = parseXml(equation.omml);
			const explicit = mathAlignment(
				mathValue(mathChild(mathChild(documentElement, 'oMathParaPr'), 'jc')),
			);
			if (explicit) return explicit;
		} catch {
			// The renderer handles an unreadable equation with a placeholder.
		}
	}
	return defaults === false ? undefined : (defaults ?? 'center');
}

export function isEquationElement(element: XmlElement): boolean {
	return (
		MATH_NAMESPACES.has(element.namespaceURI ?? '') &&
		(element.localName === 'oMath' || element.localName === 'oMathPara')
	);
}

/** Serializing the subtree supplies inherited namespaces, so consumers can parse it independently. */
export function parseEquation(element: XmlElement): TextRun | undefined {
	if (!isEquationElement(element)) return undefined;
	return {
		text: '',
		equation: {
			omml: buildXml(element),
			display: element.localName === 'oMathPara',
		},
	};
}

/**
 * The equation's XML. An unchanged imported equation keeps its source subtree (extension
 * attributes included); an edited or new one is built from the run's OMML, wrapped in
 * `m:oMathPara` when `display` and unwrapped to its `m:oMath` when not.
 */
export function writeEquation(
	doc: XmlDocument,
	run: TextRun,
	base: TextRun | undefined,
	old: XmlElement | undefined,
): XmlElement {
	const equation = run.equation;
	if (!equation || run.text !== '') throw new Error('An equation run holds no text.');
	if (
		old &&
		isEquationElement(old) &&
		base?.equation?.omml === equation.omml &&
		base.equation.display === equation.display
	)
		return old.cloneNode(true) as XmlElement;
	let source: XmlElement;
	try {
		source = parseXml(equation.omml).documentElement;
	} catch (cause) {
		throw new Error(
			`Equation markup could not be read: ${cause instanceof Error ? cause.message : String(cause)}`,
			{ cause },
		);
	}
	if (!isEquationElement(source))
		throw new Error('Equation markup must be an m:oMath or m:oMathPara element.');
	let element = doc.importNode(source, true) as XmlElement;
	if (equation.display && element.localName === 'oMath') {
		const para = doc.createElementNS(MATH_NS, 'm:oMathPara');
		para.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns:m', MATH_NS);
		para.appendChild(element);
		element = para;
	} else if (!equation.display && element.localName === 'oMathPara') {
		const inner = Array.from(element.childNodes).find(
			(node): node is XmlElement =>
				node.nodeType === 1 && (node as XmlElement).localName === 'oMath',
		);
		if (inner) element = inner;
	}
	return element;
}
