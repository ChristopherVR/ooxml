import { isEquationElement } from './equation';
import type { TextRun } from './model';
import { buildXml, parseXml, REL_NS, WORD_NS, type XmlElement } from './xml';

const REL_NAMESPACES = new Set([REL_NS, 'http://purl.oclc.org/ooxml/officeDocument/relationships']);
const WORD_NAMESPACES = new Set([WORD_NS, 'http://purl.oclc.org/ooxml/wordprocessingml/main']);
/** Word 2010's text effects, properties of a run. */
const EFFECT_NAMESPACE = 'http://schemas.microsoft.com/office/word/2010/wordml';
const MATH_NAMESPACES = new Set([
	'http://schemas.openxmlformats.org/officeDocument/2006/math',
	'http://purl.oclc.org/ooxml/officeDocument/math',
]);
const MC_NAMESPACE = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const names = (list: string) => new Set(list.split(' '));
/**
 * The WordprocessingML text a math run may hold here. The standard lets an `m:r` hold anything a
 * `w:r` may (ECMA-376 Part 1, 22.1.2.87), field instructions and objects included.
 */
const TEXT = names('t tab br cr sym noBreakHyphen softHyphen lastRenderedPageBreak');
/** The properties of a run (ECMA-376 Part 1, 17.3.2.28), its tracked changes left out. */
const RUN_PROPERTIES = names(
	'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof ' +
		'snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd ' +
		'fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath',
);
const EFFECTS = names(
	'glow shadow reflection textOutline textFill scene3d props3d ligatures numForm numSpacing ' +
		'stylisticSets cntxtAlts',
);
const BOOKMARKS = names('bookmarkStart bookmarkEnd');
/**
 * The ends of ranges in the document. No `commentReference`: the writer takes one without its
 * comment out only when the comments changed, so a collaborator could leave a dangling one behind.
 */
const RANGE_ENDS = names(
	'bookmarkStart bookmarkEnd commentRangeStart commentRangeEnd permStart permEnd ' +
		'moveFromRangeStart moveFromRangeEnd moveToRangeStart moveToRangeEnd',
);
const CHANGES = names('ins del moveFrom moveTo');

export interface FormulaOptions {
	/**
	 * Also accept what belongs to this very document: tracked changes, bookmarks, and the ends of
	 * commented and editable ranges. For an equation a collaborator sends; one from another file
	 * must not bring them.
	 */
	annotations?: boolean;
}

/**
 * What an element may hold: the parts of a formula, a run's text, the properties of a control
 * character, run properties, one text effect, or no element at all.
 */
type Place = 'formula' | 'run' | 'control' | 'properties' | 'effect' | 'leaf';

function insideMath(name: string, place: Place): Place | undefined {
	if (place === 'run') return name === 't' ? 'leaf' : name === 'rPr' ? 'formula' : undefined;
	if (place !== 'formula') return undefined;
	return name === 'r' ? 'run' : name === 'ctrlPr' ? 'control' : place;
}

function insideWord(name: string, place: Place, annotations: boolean): Place | undefined {
	if (place === 'properties') {
		if (RUN_PROPERTIES.has(name)) return 'leaf';
		if (!annotations) return undefined;
		// The former properties of a tracked change are a `w:rPr` in the present ones.
		return name === 'rPrChange' || name === 'rPr' ? place : CHANGES.has(name) ? 'leaf' : undefined;
	}
	if (place === 'formula') {
		if (name === 'proofErr' || (annotations && RANGE_ENDS.has(name))) return 'leaf';
		return annotations && CHANGES.has(name) ? place : undefined;
	}
	if (place !== 'run' && place !== 'control') return undefined;
	if (name === 'rPr') return 'properties';
	// Around the properties of a run or of a control character, a change holds just those.
	if (annotations && CHANGES.has(name)) return 'control';
	return place === 'run' && (TEXT.has(name) || (annotations && name === 'delText'))
		? 'leaf'
		: undefined;
}

/** The place inside `element`, found in `place`; undefined when it does not belong there. */
function inside(element: XmlElement, place: Place, annotations: boolean): Place | undefined {
	const name = element.localName;
	const space = element.namespaceURI ?? '';
	if (space === EFFECT_NAMESPACE)
		return place === 'effect' || (place === 'properties' && EFFECTS.has(name))
			? 'effect'
			: undefined;
	if (MATH_NAMESPACES.has(space)) return insideMath(name, place);
	return WORD_NAMESPACES.has(space) ? insideWord(name, place, annotations) : undefined;
}

/**
 * Whether an attribute means the same in any document. One whose prefix is not declared here would
 * take the meaning the document it is written to gives the prefix: `r:id` a relationship.
 */
function ownAttribute({ name, namespaceURI }: Attr): boolean {
	if (/^xml(?:ns)?(?::|$)/.test(name)) return true;
	if (!namespaceURI) return !name.includes(':');
	return !REL_NAMESPACES.has(namespaceURI) && namespaceURI !== MC_NAMESPACE;
}

/** Elements, text, CDATA sections and comments; no processing instruction or entity. */
const NODE_TYPES = new Set([1, 3, 4, 8]);

function isFormula(root: XmlElement, annotations: boolean): boolean {
	if (!MATH_NAMESPACES.has(root.namespaceURI ?? '')) return false;
	const open: { element: XmlElement; place: Place }[] = [{ element: root, place: 'formula' }];
	for (let next = open.pop(); next; next = open.pop()) {
		const place = inside(next.element, next.place, annotations);
		if (!place || !Array.from(next.element.attributes).every(ownAttribute)) return false;
		for (const child of Array.from(next.element.childNodes)) {
			if (!NODE_TYPES.has(child.nodeType)) return false;
			if (child.nodeType === 1) open.push({ element: child as XmlElement, place });
		}
	}
	return true;
}

function parsed(omml: string): XmlElement | undefined {
	try {
		return parseXml(omml).documentElement ?? undefined;
	} catch {
		return undefined;
	}
}

/**
 * Whether equation markup is only a formula: no field, link, object, picture, note or comment
 * reference in it, and nothing that names a part of its package. For markup this document did not write itself,
 * which must not bring a field that acts or a relationship that means something else here.
 */
export function onlyFormula(omml: string, { annotations = false }: FormulaOptions = {}): boolean {
	const root = parsed(omml);
	return !!root && isFormula(root, annotations);
}

/** Equation markup of another file without its bookmarks; undefined unless the rest `onlyFormula`. */
export function includedFormula(omml: string): string | undefined {
	const root = parsed(omml);
	if (!root) return undefined;
	const marks: XmlElement[] = [];
	const open = [root];
	for (let next = open.pop(); next; next = open.pop())
		for (const child of Array.from(next.childNodes)) {
			if (child.nodeType !== 1) continue;
			const element = child as XmlElement;
			if (WORD_NAMESPACES.has(element.namespaceURI ?? '') && BOOKMARKS.has(element.localName))
				marks.push(element);
			else open.push(element);
		}
	for (const mark of marks) mark.parentNode?.removeChild(mark);
	if (!isFormula(root, false)) return undefined;
	return marks.length ? buildXml(root) : omml;
}

/** More than any formula has; the markup of a longer one is not read. */
const MAX_PASTED = 1024 * 1024;

/**
 * The equation a paste brings, or undefined when its markup is not a whole equation or more than a
 * formula: any page can write the clipboard. Its bookmarks stay with the equation it was copied from.
 */
export function pastedEquation(omml: string): TextRun['equation'] {
	const formula = omml.length <= MAX_PASTED ? includedFormula(omml) : undefined;
	const root = formula === undefined ? undefined : parsed(formula);
	if (formula === undefined || !root || !isEquationElement(root)) return undefined;
	return { omml: formula, display: root.localName === 'oMathPara' };
}
