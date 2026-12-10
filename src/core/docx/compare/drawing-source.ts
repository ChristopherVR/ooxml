import { contentTypeForPart, parseContentTypes } from '../../opc/content-types';
import { parseRelationships, resolvePartPath } from '../../opc/relationships';
import { openZip } from '../../opc/zip-limits';
import { mapBlockParagraphs } from '../document-paragraphs';
import type { Block, InlineImage, PendingMediaPart } from '../model';
import { buildXml, isElement, parseXml, WORD_NS, type XmlElement } from '../xml';

const RELATIONSHIPS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const XMLNS = 'http://www.w3.org/2000/xmlns/';
const DRAWING_CHILDREN = new Set(['drawing', 'pict', 'object', 'AlternateContent']);

function inside(element: XmlElement, stop: XmlElement): boolean {
	for (let node = element.parentNode; node && node !== stop; node = node.parentNode)
		if (
			isElement(node) &&
			(node.localName === 'txbxContent' ||
				(node.namespaceURI === MC_NS && node.localName === 'Fallback'))
		)
			return true;
	return false;
}

const drawingRun = (run: XmlElement) =>
	Array.from(run.childNodes).some(
		(child) => isElement(child) && DRAWING_CHILDREN.has(child.localName ?? ''),
	);

const IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

const relationshipIds = (run: XmlElement) =>
	new Set(
		[run, ...Array.from(run.getElementsByTagName('*'))].flatMap((node) =>
			Array.from(node.attributes)
				.filter((attribute) => attribute.namespaceURI === RELATIONSHIPS_NS)
				.map((attribute) => attribute.value),
		),
	);

/** A drawing of the original as written, and the pictures its relationships name. */
export interface DrawingSources {
	xml: Map<InlineImage, { xml: string; images: Record<string, string> }>;
	/** The original pictures those drawings use, under new part names. */
	media: Map<string, PendingMediaPart>;
}

/**
 * The run XML of each drawing of the main document story, by the model's image, so the
 * comparison can carry a drawing deleted from the original into the result as written. Only a
 * drawing whose relationships all name pictures is given, with those pictures under new
 * part names; none are when the drawings of the XML and the model do not line up one for one.
 */
export async function readDrawingSources(
	bytes: Uint8Array,
	blocks: Block[],
): Promise<DrawingSources> {
	const sources: DrawingSources = { xml: new Map(), media: new Map() };
	const images: InlineImage[] = [];
	mapBlockParagraphs(blocks, (paragraph) => {
		for (const run of paragraph.runs) if (run.image) images.push(run.image);
		return paragraph;
	});
	if (!images.length) return sources;
	const zip = await openZip(bytes);
	const xml = await zip.file('word/document.xml')?.async('string');
	const root = xml ? parseXml(xml).documentElement : undefined;
	const body = root?.getElementsByTagNameNS(WORD_NS, 'body')[0];
	if (!root || !body) return sources;
	const runs = Array.from(body.getElementsByTagNameNS(WORD_NS, 'r')).filter(
		(run) => drawingRun(run) && !inside(run, body),
	);
	if (runs.length !== images.length) return sources;
	const relationships = parseRelationships(
		await zip.file('word/_rels/document.xml.rels')?.async('string'),
	);
	const types = parseContentTypes(await zip.file('[Content_Types].xml')?.async('string'));
	const renamed = new Map<string, string>();
	for (const [index, run] of runs.entries()) {
		const image = images[index]!;
		const named: Record<string, string> = {};
		let carried = true;
		for (const id of relationshipIds(run)) {
			const relationship = relationships.get(id);
			const part =
				relationship?.type === IMAGE && relationship.mode === 'Internal'
					? resolvePartPath('word/document.xml', relationship.target)
					: undefined;
			const file = part ? zip.file(part) : undefined;
			const contentType = part && contentTypeForPart(types, part);
			if (!part || !file || !contentType) {
				carried = false;
				break;
			}
			let name = renamed.get(part);
			if (!name) {
				name = `word/media/compare-original-${renamed.size + 1}${part.match(/\.[^./]+$/)?.[0] ?? ''}`;
				renamed.set(part, name);
				sources.media.set(name, { bytes: await file.async('uint8array'), contentType });
			}
			named[id] = name;
		}
		if (!carried) continue;
		const copy = run.cloneNode(true) as XmlElement;
		for (const attribute of Array.from(root.attributes))
			if (attribute.name.startsWith('xmlns:') && attribute.localName !== copy.prefix)
				copy.setAttributeNS(XMLNS, attribute.name, attribute.value);
		sources.xml.set(image, { xml: buildXml(copy), images: named });
	}
	return sources;
}
