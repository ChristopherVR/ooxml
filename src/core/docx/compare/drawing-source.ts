import { cellSourceBlocks } from '../cell-blocks';
import { documentRevisionBlockLists } from '../document-paragraphs';
import type { Block, DocumentModel, InlineImage } from '../model';
import { buildXml, getW, isElement, parseXml, WORD_NS, type XmlElement } from '../xml';
import type { OriginalParts, SourceRelationship } from './part-import';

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

const relationshipIds = (run: XmlElement) =>
	new Set(
		[run, ...Array.from(run.getElementsByTagName('*'))].flatMap((node) =>
			Array.from(node.attributes)
				.filter((attribute) => attribute.namespaceURI === RELATIONSHIPS_NS)
				.map((attribute) => attribute.value),
		),
	);

/** A drawing of the original as written, with the relationships its XML names. */
export interface DrawingSource {
	xml: string;
	relationships: Record<string, SourceRelationship>;
}

/** The drawings of a story's paragraphs in document order, nested tables included. */
function storyImages(blocks: readonly Block[], images: InlineImage[] = []): InlineImage[] {
	for (const block of blocks)
		if (block.type === 'paragraph') {
			for (const run of block.runs) if (run.image) images.push(run.image);
		} else
			for (const row of block.rows)
				for (const cell of row) storyImages(cellSourceBlocks(cell), images);
	return images;
}

/** One story of the original: its part, the XML element holding it, and its blocks. */
interface Story {
	part: string;
	root: XmlElement;
	blocks: readonly Block[];
}

/** What is read of the package that holds the drawings. */
type SourceParts = Pick<OriginalParts, 'xml' | 'relationships' | 'relationship'>;

/** The stories of the original that hold drawings: the body, headers, footers and notes. */
async function originalStories(parts: SourceParts, model: DocumentModel): Promise<Story[]> {
	const documents = new Map<string, XmlElement | undefined>();
	const rootOf = async (part: string) => {
		if (!documents.has(part)) {
			const xml = await parts.xml(part);
			documents.set(part, xml ? (parseXml(xml).documentElement ?? undefined) : undefined);
		}
		return documents.get(part);
	};
	const stories: Story[] = [];
	const body = (await rootOf('word/document.xml'))?.getElementsByTagNameNS(WORD_NS, 'body')[0];
	if (body) stories.push({ part: 'word/document.xml', root: body, blocks: model.blocks });
	for (const section of model.sections ?? [])
		for (const slots of [section.headers, section.footers])
			for (const story of [slots?.default, slots?.first, slots?.even]) {
				const root = story?.partName && (await rootOf(story.partName));
				if (story?.partName && root)
					stories.push({ part: story.partName, root, blocks: story.blocks });
			}
	const documentRelationships = await parts.relationships('word/document.xml');
	for (const [kind, notes] of [
		['footnote', model.footnotes],
		['endnote', model.endnotes],
	] as const) {
		if (!notes?.length) continue;
		const relationship = [...documentRelationships.values()].find(
			(item) => item.mode === 'Internal' && item.type.endsWith(`/${kind}s`),
		);
		const part = relationship && `word/${relationship.target.replace(/^\/?word\//, '')}`;
		const root = part && (await rootOf(part));
		if (!part || !root) continue;
		const elements = new Map(
			Array.from(root.getElementsByTagNameNS(WORD_NS, kind)).map((element) => [
				getW(element, 'id'),
				element,
			]),
		);
		for (const note of notes) {
			const element = elements.get(note.id);
			if (element) stories.push({ part, root: element, blocks: note.blocks });
		}
	}
	return stories;
}

/**
 * The run XML of each drawing of the original's stories (the body, headers, footers, footnotes
 * and endnotes), by the model's image, so the comparison can carry a drawing deleted from the
 * original into the result as written. The parts each names (pictures, charts and their
 * workbooks, diagrams, embedded objects) are copied under new names through `parts`, and its
 * links kept as written. A story whose drawings in the XML and the model do not line up one for
 * one gives none.
 */
export async function readDrawingSources(
	parts: SourceParts,
	model: DocumentModel,
): Promise<Map<InlineImage, DrawingSource>> {
	const sources = new Map<InlineImage, DrawingSource>();
	for (const { part, root, blocks } of await originalStories(parts, model)) {
		const images = storyImages(blocks);
		if (!images.length) continue;
		const runs = Array.from(root.getElementsByTagNameNS(WORD_NS, 'r')).filter(
			(run) => drawingRun(run) && !inside(run, root),
		);
		if (runs.length !== images.length) continue;
		const declarations = root.ownerDocument.documentElement;
		for (const [index, run] of runs.entries()) {
			const relationships: Record<string, SourceRelationship> = {};
			let carried = true;
			for (const id of relationshipIds(run)) {
				const relationship = await parts.relationship(part, id);
				if (!relationship) {
					carried = false;
					break;
				}
				relationships[id] = relationship;
			}
			if (!carried) continue;
			const copy = run.cloneNode(true) as XmlElement;
			for (const attribute of Array.from(declarations?.attributes ?? []))
				if (attribute.name.startsWith('xmlns:') && attribute.localName !== copy.prefix)
					copy.setAttributeNS(XMLNS, attribute.name, attribute.value);
			sources.set(images[index]!, { xml: buildXml(copy), relationships });
		}
	}
	return sources;
}

/**
 * Adds to a saved result the parts of the original that its carried drawings and comment
 * bodies name (pictures, charts, diagrams, embedded objects), with what they relate to.
 */
export function addOriginalParts(
	bytes: Uint8Array,
	result: DocumentModel,
	parts: OriginalParts,
): Promise<Uint8Array> {
	const images = documentRevisionBlockLists(result).flatMap((blocks) => storyImages(blocks));
	for (const relationships of [
		...images.map((image) => image.sourceRelationships),
		...(result.comments ?? []).map((comment) => comment.contentRelationships),
	])
		for (const relationship of Object.values(relationships ?? {}))
			if (relationship.partName) parts.use(relationship.partName);
	return parts.addTo(bytes);
}
