// Whether markup a co-author's editor put in a field of the model only formats: what the writers copy
// as it is besides comments, drawings and equations (`shared-markup.ts`). A field instruction, a
// macro of a form field, an object or a relationship in it would act in the saved file.
import { PPR_ORDER } from '../tab-stops';
import { RPR_ORDER } from '../element-order';
import { NS } from '../../xml/index';
import { parseXml, WORD_NS, type XmlElement } from '../xml';

const names = (list: string) => list.split(' ');
/**
 * The WordprocessingML of paragraph, run, table, section and form field properties (ECMA-376
 * Part 1, 17.3 to 17.6 and 17.16). Not here: header and footer references, printer settings and
 * the macros of a form field.
 */
const PROPERTIES: ReadonlySet<string> = new Set([
	...PPR_ORDER,
	...RPR_ORDER,
	...names(
		'pPr numPr ilvl numId numberingChange top left start bottom right end between bar insideH ' +
			'insideV tl2br tr2bl tab tblPr tblPrEx tblStyle tblpPr tblOverlap bidiVisual ' +
			'tblStyleRowBandSize tblStyleColBandSize tblW tblCellSpacing tblInd tblBorders tblLayout ' +
			'tblCellMar tblLook tblCaption tblDescription tblPrChange tblPrExChange tblGrid gridCol ' +
			'tblGridChange trPr gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader hidden ' +
			'trPrChange tcPr tcW gridSpan hMerge vMerge tcBorders noWrap tcMar tcFitText vAlign ' +
			'hideMark headers header cellIns cellDel cellMerge tcPrChange footnotePr endnotePr pos ' +
			'numFmt numStart numRestart type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols col ' +
			'formProt noEndnote titlePg rtlGutter docGrid sectPrChange ffData name enabled calcOnExit ' +
			'helpText statusText checkBox size sizeAuto default checked ddList result listEntry ' +
			'textInput maxLength format label tabIndex',
	),
]);
/** A phonetic guide: its properties, and its two runs of text. */
const RUBY: ReadonlySet<string> = new Set([
	...RPR_ORDER,
	...names('ruby rubyPr rubyAlign hps hpsRaise hpsBaseText lid dirty rt rubyBase r rPr t'),
]);
/** Drawings, charts, diagrams and Word's extensions of run and paragraph properties. */
const FORMATTING_NAMESPACE =
	/^http:\/\/schemas\.(?:openxmlformats\.org\/drawingml\/2006\/(?:main|chart|diagram)$|microsoft\.com\/office\/(?:drawing\/20\d\d\/|word\/20\d\d\/wordml(?:\/|$)))/;
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const XMLNS = 'http://www.w3.org/2000/xmlns/';
/** More than any of these fields has; longer markup is not read. */
const MAX_LENGTH = 1024 * 1024;

/** The elements of a drawing that show a picture of the package (`r:embed`). */
const PICTURE = /^(?:blip|svgBlip|imgLayer)$/;

/**
 * Whether an attribute names no relationship, but for the picture of `element`: those are added to
 * `pictures`. One whose prefix the markup does not declare would take the meaning that the document
 * it is written to gives the prefix. An empty one names none: the layouts of SmartArt have
 * `r:blip=""` on every shape.
 */
function plainAttribute(
	{ name, value, localName, namespaceURI }: Attr,
	element: XmlElement,
	pictures: string[],
): boolean {
	if (value === '' && name.startsWith('r:')) return true;
	if (namespaceURI === XMLNS || name.startsWith('xml:')) return true;
	if (!namespaceURI) return !name.includes(':');
	if (namespaceURI === NS.r && localName === 'embed' && PICTURE.test(element.localName))
		return !!pictures.push(value);
	return namespaceURI !== MC && !/\/relationships$/.test(namespaceURI);
}

/** The choices of `mc:AlternateContent` are each checked like the rest. */
function plainElement(element: XmlElement, word: ReadonlySet<string>, pictures: string[]): boolean {
	const { localName, namespaceURI } = element;
	const known =
		namespaceURI === WORD_NS
			? word.has(localName)
			: namespaceURI === MC
				? /^(?:AlternateContent|Choice|Fallback)$/.test(localName)
				: FORMATTING_NAMESPACE.test(namespaceURI ?? '') && !/^(?:hlink|snd$)/.test(localName);
	return (
		known &&
		Array.from(element.attributes).every((attribute) =>
			plainAttribute(attribute, element, pictures),
		)
	);
}

/** The ids of the pictures that `xml` shows when it holds only the elements of `word`. */
function readKnown(xml: string, word: ReadonlySet<string>): readonly string[] | undefined {
	if (xml.length > MAX_LENGTH) return undefined;
	const content = xml.replace(/^\uFEFF?<\?xml [^?>]{0,200}\?>/, '');
	let root: XmlElement | null;
	try {
		// Some fields hold several elements, without the prefixes that the root of their part declares:
		// a, c and r for a chart (`innerXml`). All other readers keep the declarations.
		root = parseXml(
			`<x xmlns:w="${WORD_NS}" xmlns:a="${NS.a}" xmlns:c="${NS.c}" xmlns:r="${NS.r}">${content}</x>`,
		).documentElement;
	} catch {
		return undefined;
	}
	const pictures: string[] = [];
	const open = root ? [root] : [];
	for (let next = open.pop(); next; next = open.pop()) {
		if (next !== root && !plainElement(next, word, pictures)) return undefined;
		for (const child of Array.from(next.childNodes)) {
			// Text, CDATA sections and comments besides elements; no processing instruction.
			if (![1, 3, 4, 8].includes(child.nodeType)) return undefined;
			if (child.nodeType === 1) open.push(child as XmlElement);
		}
	}
	return root ? pictures : undefined;
}

/** Results by markup: every edit asks for the same ones again. */
const results = new Map<string, readonly string[] | undefined>();
/** How much markup `results` may hold, in characters. */
const MAX_KNOWN = 8 * 1024 * 1024;
let known = 0;

/** Whether `xml` holds only formatting, with no pictures but those whose ids `isPicture` knows. */
export function onlyFormatting(
	xml: string,
	isPicture: (id: string) => boolean = () => false,
): boolean {
	if (!results.has(xml)) {
		if ((known += xml.length) > MAX_KNOWN) {
			results.clear();
			known = xml.length;
		}
		results.set(xml, readKnown(xml, PROPERTIES));
	}
	return !!results.get(xml)?.every(isPicture);
}
/** Whether `xml` holds only a phonetic guide. */
export const onlyPhoneticGuide = (xml: string): boolean => !!readKnown(xml, RUBY);
