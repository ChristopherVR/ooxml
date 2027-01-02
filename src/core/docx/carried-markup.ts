// What may be in the markup of a drawing that is carried to another document (`carried-drawings.ts`).
// It can come from the clipboard, where any page can write, and from a file of anybody: elements are
// known by their namespace, and nothing that is kept runs, leads out of the document or names a part
// of a kind that is not in the table below.
import { fetches } from '../drawingml/plain-picture/workbook-formulas';
import { Remover } from '../xml/remover';
import { MAX_ATTRIBUTES } from './carried-limits';
import { REL_NS, WORD_NS, elements, isElement, makeW, type XmlElement } from './xml';

/** The DrawingML vocabularies, and the extensions of them that Office writes. */
const KNOWN =
	/^http:\/\/schemas\.(?:openxmlformats\.org\/(?:markup-compatibility\/2006|drawingml\/2006\/(?:main|picture|wordprocessingDrawing|chart|chartDrawing|diagram|lockedCanvas|compatibility))|microsoft\.com\/office\/(?:drawing\/\d[\w/]*|word\/2010\/wordprocessing(?:Shape|Group|Canvas|Drawing)))$/;
const WP14 = 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing';
const XMLNS = 'http://www.w3.org/2000/xmlns/';
const XML = 'http://www.w3.org/XML/1998/namespace';

const DRAWINGML = 'http://schemas.openxmlformats.org/drawingml/2006/';
const WORD_2010 = 'http://schemas.microsoft.com/office/word/2010/wordprocessing';
/** What a graphic may be: no embedded object, ink or 3D model. */
const GRAPHICS: ReadonlySet<string | null> = new Set([
	...['picture', 'chart', 'diagram', 'lockedCanvas'].map((name) => `${DRAWINGML}${name}`),
	...['Shape', 'Group', 'Canvas'].map((name) => `${WORD_2010}${name}`),
	'http://schemas.microsoft.com/office/drawing/2014/chartex',
]);

/** Links, sounds, printer settings, and the chain of boxes that the drawing was in. */
const DROPPED: ReadonlySet<string> = new Set(
	'hlinkClick hlinkHover hlinkMouseOver snd printSettings linkedTxbx'.split(' '),
);
const REFUSED: ReadonlySet<string> = new Set(['contentPart', 'audioCd', 'cameraTool']);

/** The kinds of part that an attribute names, by element and attribute. */
const REFERENCES: Readonly<Record<string, readonly string[]>> = {
	'blip embed': ['image'],
	'svgBlip embed': ['image'],
	'chart id': ['chart', 'chartEx'],
	'relIds dm': ['diagramData'],
	'relIds lo': ['diagramLayout'],
	'relIds qs': ['diagramQuickStyle'],
	'relIds cs': ['diagramColors'],
	'externalData id': ['package'],
	'userShapes id': ['chartUserShapes'],
};

/** A part that the markup names, and where. */
export interface PartReference {
	attribute: Attr;
	kinds: readonly string[];
	/** The id is one of the part with the drawing, not of the part with the reference. */
	ofDrawing?: true;
	/** What to leave out when the part cannot come along; the whole drawing when undefined. */
	optional: XmlElement | undefined;
}

const refuse = (what: string): never => {
	throw new Error(`Not carried: ${what}`);
};

/** What names the cells of a chart. */
const CELLS: ReadonlySet<string> = new Set(['f', 'nf', 'sqref']);
/** A workbook and its folder before the name of a sheet: the cells are in the workbook that the chart brings. */
const BOOK = /(^|[(,]\s*)('?)(?:(?<=')[^'[\]]*)?\[[^[\]]+\]/gu;

/** Leaves the name of its workbook out of a reference of a chart, which may lead nowhere else. */
function keepInWorkbook(reference: XmlElement): void {
	const text = reference.textContent ?? '';
	const own = text.replace(BOOK, '$1$2');
	if (elements(reference).length || fetches(own)) refuse('reference to something outside');
	if (own !== text) reference.textContent = own;
}

/**
 * Removes from `root` what another document must not get, and returns the parts it names; throws when
 * the drawing would not be whole without it. What an extension list holds is left out instead.
 */
export function cleanMarkup(root: XmlElement): PartReference[] {
	const references: PartReference[] = [];
	const remover = new Remover();
	const visitAttributes = (element: XmlElement, extension: XmlElement | undefined) => {
		for (const attribute of Array.from(element.attributes)) {
			const { namespaceURI: namespace, localName, value } = attribute;
			if (namespace === XMLNS || namespace === XML) continue;
			if (namespace === REL_NS) {
				if (!value) continue;
				const kinds = REFERENCES[`${element.localName} ${localName}`];
				if (kinds)
					references.push({
						...{ attribute, kinds },
						// A chart without its workbook shows the same, and cannot be edited.
						optional: element.localName === 'externalData' ? element : extension,
					});
				// A picture that is also a link stays the picture.
				else if (localName === 'link' && element.getAttributeNS(REL_NS, 'embed'))
					element.removeAttributeNode(attribute);
				else refuse(`${element.localName} ${attribute.name}`);
			} else if (element.localName === 'dataModelExt' && localName === 'relId')
				references.push({
					...{ attribute, kinds: ['diagramDrawing'] },
					...{ ofDrawing: true, optional: extension ?? element },
				});
			else if (
				namespace
					? namespace === WP14 || !KNOWN.test(namespace)
					: localName === 'macro' || (localName === 'textlink' && fetches(value))
			)
				element.removeAttributeNode(attribute);
		}
	};
	/** `around` is how many namespaces the elements around it declare: writing it looks through them. */
	const visit = (element: XmlElement, extension?: XmlElement, around = 0): void => {
		const { localName, attributes } = element;
		let declared = around;
		if (attributes.length > MAX_ATTRIBUTES) refuse('attributes');
		for (const { namespaceURI } of Array.from(attributes)) if (namespaceURI === XMLNS) declared++;
		if (declared > MAX_ATTRIBUTES) refuse('namespaces');
		if (!KNOWN.test(element.namespaceURI ?? '') || REFUSED.has(localName)) refuse(element.nodeName);
		if (localName === 'graphicData' && !GRAPHICS.has(element.getAttribute('uri')))
			refuse('graphic');
		if (localName === 'txbx') element.removeAttribute('id');
		visitAttributes(element, extension);
		for (const child of Array.from(element.childNodes)) {
			if (!isElement(child)) {
				// Text, also in a CDATA section; no comments or instructions.
				if (child.nodeType !== 3 && child.nodeType !== 4) remover.remove(child);
			} else if (DROPPED.has(child.localName)) remover.remove(child);
			else if (child.localName === 'txbxContent' && child.namespaceURI === WORD_NS) {
				// The model has the text, which is checked as all text is.
				const empty = makeW(child.ownerDocument, 'txbxContent');
				empty.appendChild(makeW(child.ownerDocument, 'p'));
				remover.remove(child, empty);
			} else if (child.localName === 'ext' && child.hasAttribute('uri')) {
				const before = references.length;
				try {
					visit(child, child, declared);
				} catch {
					references.length = before;
					remover.remove(child);
				}
			} else visit(child, extension, declared);
		}
		if (CELLS.has(localName)) keepInWorkbook(element);
	};
	visit(root);
	return references;
}

/** More prefixes than Office has, and more characters than a drawing with many choices has in lists. */
const MAX_PREFIXES = 50;
const MAX_LISTED = 50_000;

/** The namespaces that `element` declares, by their prefix. */
const declaredOn = (element: XmlElement): [prefix: string, namespace: string][] =>
	Array.from(element.attributes).flatMap(({ prefix, localName, value }) =>
		prefix === 'xmlns' ? [[localName, value]] : [],
	);

/**
 * Declares on `holder` the prefixes that values in `root` name, as they are declared around it. The
 * namespaces are handed down: to look one up walks through all the elements around the value.
 */
export function declareNamedPrefixes(root: XmlElement, holder: XmlElement): void {
	const named = new Map<string, string>();
	let listed = 0;
	const visit = (element: XmlElement, around: ReadonlyMap<string, string>): void => {
		const own = declaredOn(element);
		const scope = own.length ? new Map([...around, ...own]) : around;
		for (const { localName, value } of Array.from(element.attributes)) {
			if (localName !== 'Requires' && localName !== 'Ignorable') continue;
			listed += value.length;
			if (listed > MAX_LISTED) refuse('list of prefixes');
			for (const prefix of value.split(/\s+/).filter(Boolean)) {
				const namespace = scope.get(prefix);
				// One declaration serves all of them.
				if (!namespace || (named.get(prefix) ?? namespace) !== namespace)
					refuse(`prefix ${prefix}`);
				else named.set(prefix, namespace);
				if (named.size > MAX_PREFIXES) refuse('prefixes');
			}
		}
		for (const child of elements(element)) visit(child, scope);
	};
	const outside: XmlElement[] = [];
	for (let up = root.parentNode; up && isElement(up); up = up.parentNode) outside.unshift(up);
	const around = outside.flatMap(declaredOn);
	if (around.length > MAX_ATTRIBUTES) refuse('namespaces');
	visit(root, new Map(around));
	for (const [prefix, namespace] of named)
		holder.setAttributeNS(XMLNS, `xmlns:${prefix}`, namespace);
}
