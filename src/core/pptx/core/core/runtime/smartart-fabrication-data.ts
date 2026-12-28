/**
 * Fabricate the diagram DATA part (`ppt/diagrams/dataN.xml`) for an
 * SDK-created SmartArt element. The writer lives in `diagram/write/data`; this
 * facade keeps the pptx names and mints model ids through the pptx GUID
 * generator.
 */
import {
	buildDiagramNodeGuidMap,
	buildDiagramPresentationGuidMap,
	writeFabricatedDiagramData,
	type DiagramDefinitionIds,
	type FabricatedDiagramDataOptions,
} from '../../../../diagram/write/data';
import type {
	PptxSmartArtData,
	PptxSmartArtNode,
	PptxSmartArtTextParagraph,
	XmlObject,
} from '../../types';
import type { SmartArtPartLinks } from './smartart-part-links';
import {
	buildPointFromParagraphs,
	newSmartArtGuid,
	shouldRebuildFromParagraphs,
} from './smartart-xml-builders';

export {
	DIAGRAM_DATA_XMLNS as DGM_XMLNS,
	DIAGRAM_XML_PROLOG as XML_PROLOG,
	diagramAvLstXml as avLstXml,
	escapeDiagramXml as xmlEscape,
	type FabricatedDiagramDataOptions,
} from '../../../../diagram/write/data';

/** Unique-id URNs of the fabricated layout / quick-style / colors parts. */
export type FabricatedDefIds = DiagramDefinitionIds;

/** The stable `nodeId -> {GUID}` model-id map shared by the data and drawing parts. */
export function buildNodeGuidMap(
	nodes: PptxSmartArtData['nodes'],
	guid: () => string = newSmartArtGuid,
): Map<string, string> {
	return buildDiagramNodeGuidMap(nodes, guid);
}

/** Stable presentation-point ids for cached drawing shapes. */
export function buildPresentationGuidMap(
	nodes: PptxSmartArtData['nodes'],
	guid: () => string = newSmartArtGuid,
): Map<string, string> {
	return buildDiagramPresentationGuidMap(nodes, guid);
}

/** Build the complete `dataN.xml` payload for a fabricated SmartArt diagram. */
export function buildFabricatedDiagramDataXml(
	data: PptxSmartArtData,
	ids: DiagramDefinitionIds,
	options: FabricatedDiagramDataOptions = {},
): string {
	return writeFabricatedDiagramData(data, ids, { createModelId: newSmartArtGuid, ...options });
}

/**
 * Whether `value` holds only `a` and `dgm` elements, and no attribute with a prefix other than
 * those of a link written against this part's relationships.
 */
function isSelfContained(value: unknown, link = false): boolean {
	if (Array.isArray(value)) return value.every((item) => isSelfContained(item, link));
	if (!value || typeof value !== 'object') return true;
	return Object.entries(value).every(([key, child]) =>
		key.startsWith('@_') || key === '#text'
			? !key.includes(':') || (link && (key === '@_r:id' || key === '@_xmlns:r'))
			: (key.startsWith('a:') || key.startsWith('dgm:')) &&
				isSelfContained(child, key === 'a:hlinkClick' || key === 'a:hlinkMouseOver'),
	);
}

/** The node's paragraphs with their links named by the new data part's relationships. */
function linkedParagraphs(
	paragraphs: PptxSmartArtTextParagraph[],
	links: SmartArtPartLinks,
): PptxSmartArtTextParagraph[] {
	return paragraphs.map((paragraph) => ({
		...paragraph,
		items: paragraph.items.map((item) =>
			item.kind === 'run' && item.run.rPr
				? {
						...item,
						run: { ...item.run, rPr: links.apply(item.run.rPr as XmlObject, item.run.style) },
					}
				: item,
		),
	}));
}

/**
 * The `dgm:t` of a node whose runs have a look or a link of their own. The new data part declares
 * two prefixes and relationships only for links, so text that needs more is written plain.
 */
export function fabricatedNodeTextBody(
	node: PptxSmartArtNode,
	build: (body: XmlObject) => string,
	links?: SmartArtPartLinks,
): string | undefined {
	if (!node.text || !shouldRebuildFromParagraphs(node)) return undefined;
	const paragraphs = links ? linkedParagraphs(node.paragraphs, links) : node.paragraphs;
	const body = buildPointFromParagraphs(paragraphs, node.text);
	return isSelfContained(body) ? build({ 'dgm:t': body }) : undefined;
}
