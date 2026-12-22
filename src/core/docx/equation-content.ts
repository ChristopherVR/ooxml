import { parseXml, REL_NS, WORD_NS, type XmlElement } from './xml';

const REL_NAMESPACES = new Set([REL_NS, 'http://purl.oclc.org/ooxml/officeDocument/relationships']);
const WORD_NAMESPACES = new Set([
	WORD_NS,
	'http://purl.oclc.org/ooxml/wordprocessingml/main',
	'http://schemas.microsoft.com/office/word/2010/wordml',
]);
const MATH_NAMESPACES = new Set([
	'http://schemas.openxmlformats.org/officeDocument/2006/math',
	'http://purl.oclc.org/ooxml/officeDocument/math',
]);
/**
 * The WordprocessingML a formula needs: its text and the formatting of that text. An `m:r` may hold
 * anything a `w:r` may (ECMA-376 Part 1, 22.1.2.87), field instructions and objects included.
 */
const TEXT = new Set(['t', 'tab', 'br', 'cr', 'sym', 'noBreakHyphen', 'softHyphen', 'proofErr']);
/** What run properties never hold, however the markup nests it. */
const NOT_FORMATTING =
	/^(?:r|p|fld.*|instr.*|delInstr.*|hyperlink|object|drawing|pict|control|sdt|altChunk|smartTag|customXml)$/i;

/**
 * Whether equation markup is only a formula: no field, link, object, note or tracked change in it,
 * and nothing that names a part of its package. For markup of another document, which must not
 * bring a field that acts or a relationship that means something else here.
 */
export function onlyFormula(omml: string): boolean {
	let root: XmlElement;
	try {
		root = parseXml(omml).documentElement;
	} catch {
		return false;
	}
	const open: { element: XmlElement; formatting: boolean }[] = [
		{ element: root, formatting: false },
	];
	for (let next = open.pop(); next; next = open.pop()) {
		const { element } = next;
		const space = element.namespaceURI ?? '';
		const word = WORD_NAMESPACES.has(space);
		const formatting = word && (next.formatting || element.localName === 'rPr');
		if (formatting && NOT_FORMATTING.test(element.localName)) return false;
		if (!formatting && !MATH_NAMESPACES.has(space) && !(word && TEXT.has(element.localName)))
			return false;
		for (const attribute of Array.from(element.attributes))
			if (REL_NAMESPACES.has(attribute.namespaceURI ?? '')) return false;
		for (const child of Array.from(element.childNodes))
			if (child.nodeType === 1) open.push({ element: child as XmlElement, formatting });
	}
	return true;
}
