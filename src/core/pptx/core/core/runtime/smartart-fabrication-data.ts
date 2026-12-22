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
import type { PptxSmartArtData, PptxSmartArtNode, XmlObject } from '../../types';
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

/** Whether `value` holds only `a` and `dgm` elements, and no attribute with a prefix. */
function isSelfContained(value: unknown): boolean {
	if (Array.isArray(value)) return value.every(isSelfContained);
	if (!value || typeof value !== 'object') return true;
	return Object.entries(value).every(([key, child]) =>
		key.startsWith('@_') || key === '#text'
			? !key.includes(':')
			: (key.startsWith('a:') || key.startsWith('dgm:')) && isSelfContained(child),
	);
}

/**
 * The `dgm:t` of a node whose runs have a look of their own. The new data part declares two
 * prefixes and has no relationships of its own, so text that needs more (a link of a pasted
 * diagram) is written plain.
 */
export function fabricatedNodeTextBody(
	node: PptxSmartArtNode,
	build: (body: XmlObject) => string,
): string | undefined {
	if (!node.text || !shouldRebuildFromParagraphs(node)) return undefined;
	const body = buildPointFromParagraphs(node.paragraphs, node.text);
	return isSelfContained(body) ? build({ 'dgm:t': body }) : undefined;
}
