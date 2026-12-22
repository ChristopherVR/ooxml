import { buildXml, parseXml, REL_NS, WORD_NS, type XmlElement } from './xml';

const REL_NAMESPACES = new Set([REL_NS, 'http://purl.oclc.org/ooxml/officeDocument/relationships']);
const WORD_NAMESPACES = new Set([WORD_NS, 'http://purl.oclc.org/ooxml/wordprocessingml/main']);
/** Word 2010's text effects, properties of a run. */
const EFFECT_NAMESPACE = 'http://schemas.microsoft.com/office/word/2010/wordml';
const MATH_NAMESPACES = new Set([
	'http://schemas.openxmlformats.org/officeDocument/2006/math',
	'http://purl.oclc.org/ooxml/officeDocument/math',
]);
const names = (list: string) => new Set(list.split(' '));
/**
 * The WordprocessingML a formula needs: its text and the formatting of that text. An `m:r` may hold
 * anything a `w:r` may (ECMA-376 Part 1, 22.1.2.87), field instructions and objects included.
 */
const TEXT = names('t tab br cr sym noBreakHyphen softHyphen proofErr rPr');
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
const CHANGES = names(
	'ins del moveFrom moveTo moveFromRangeStart moveFromRangeEnd moveToRangeStart moveToRangeEnd ' +
		'rPrChange delText',
);

export interface FormulaOptions {
	/**
	 * Also accept what belongs to this very document: tracked changes and bookmarks. For an equation
	 * a collaborator sends; one from another file must not bring them.
	 */
	annotations?: boolean;
}

/** What an element may hold: the parts of a formula, run properties, or one text effect. */
type Place = 'formula' | 'properties' | 'effect';

/** The place inside `element`, found in `place`; undefined when it does not belong there. */
function inside(element: XmlElement, place: Place, annotations: boolean): Place | undefined {
	const name = element.localName;
	const space = element.namespaceURI ?? '';
	if (space === EFFECT_NAMESPACE) {
		if (place === 'effect' || (place === 'properties' && EFFECTS.has(name))) return 'effect';
		return undefined;
	}
	if (place === 'effect') return undefined;
	if (WORD_NAMESPACES.has(space)) {
		if (annotations && (CHANGES.has(name) || BOOKMARKS.has(name))) return place;
		if (place === 'properties')
			// The former properties of a tracked change are a `w:rPr` in the present ones.
			return RUN_PROPERTIES.has(name) || (annotations && name === 'rPr') ? place : undefined;
		if (!TEXT.has(name)) return undefined;
		return name === 'rPr' ? 'properties' : place;
	}
	return place === 'formula' && MATH_NAMESPACES.has(space) ? place : undefined;
}

function isFormula(root: XmlElement, annotations: boolean): boolean {
	if (!MATH_NAMESPACES.has(root.namespaceURI ?? '')) return false;
	const open: { element: XmlElement; place: Place }[] = [{ element: root, place: 'formula' }];
	for (let next = open.pop(); next; next = open.pop()) {
		const place = inside(next.element, next.place, annotations);
		if (!place) return false;
		for (const attribute of Array.from(next.element.attributes))
			if (REL_NAMESPACES.has(attribute.namespaceURI ?? '')) return false;
		for (const child of Array.from(next.element.childNodes))
			if (child.nodeType === 1) open.push({ element: child as XmlElement, place });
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
 * Whether equation markup is only a formula: no field, link, object, picture, note or comment in
 * it, and nothing that names a part of its package. For markup this document did not write itself,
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
