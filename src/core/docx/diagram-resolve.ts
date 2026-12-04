// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Reads the parts of a document's SmartArt through the format-neutral `diagram` area (its loader
// and layout engine). Only a document with a diagram loads this module (`parse.ts`).
import { loadDiagram, parseDiagramDataModel } from '../diagram/index';
import { parseRelationships, resolvePartPath } from '../opc/index';
import { diagramNotice, isDrawingRelationship, type DocxDiagram } from './diagram';
import { diagramsIn } from './diagram-document';
import { diagramNodesInTreeOrder } from './diagram-nodes';
import type { Block } from './model';

/**
 * Reads the diagram's parts from the package and completes the model: node text, layout and style
 * identification, the cached drawing and the honest rendering status. Never throws; problems go to
 * `issues`.
 */
export async function resolveDiagramParts(
	diagram: DocxDiagram,
	readText: (partName: string) => Promise<string | undefined>,
): Promise<void> {
	const hostPart = 'word/document.xml';
	// Only the drawing the data model names is offered to the loader: guessing among a document's
	// drawing relationships could attach another diagram's drawing.
	const dataPart = diagram.parts.data?.partName;
	let declaredDrawing: string | undefined;
	try {
		const dataXml = dataPart ? await readText(dataPart) : undefined;
		declaredDrawing = dataXml ? parseDiagramDataModel(dataXml).drawingRelId : undefined;
	} catch {
		// Reported by loadDiagram below.
	}
	const offered = Object.entries(diagram.hostRelationships).filter(
		([id]) => id === declaredDrawing || !isDrawingRelationship(diagram, id),
	);
	const loaded = await loadDiagram(hostPart, diagram.relationshipIds, {
		hostRelationships: () => new Map(offered.map(([id, name]) => [id, `/${name}`])),
		resolvePath: resolvePartPath,
		readText,
		readRelationshipEntries: async (relsPart) => {
			const xml = await readText(relsPart);
			if (!xml) return undefined;
			try {
				return [...parseRelationships(xml).values()].map(({ id, type, target, mode }) => ({
					id,
					type,
					target,
					...(mode ? { mode } : {}),
				}));
			} catch {
				return undefined;
			}
		},
	});
	// Relationship problems were already recorded while parsing the host markup.
	const known = new Set(diagram.issues.map((issue) => `${issue.code}|${issue.message}`));
	const fresh = loaded.issues.filter(
		(issue) =>
			!issue.code.startsWith('DIAGRAM_RELATIONSHIP_') &&
			!known.has(`${issue.code}|${issue.message}`),
	);
	diagram.issues.push(...fresh);
	if (loaded.layoutSource) diagram.layoutSource = loaded.layoutSource;
	if (loaded.paths.drawing && loaded.drawingRelId)
		diagram.parts.drawing = {
			relId: loaded.drawingRelId,
			partName: loaded.paths.drawing,
			...(loaded.drawingOwnerPart ? { ownerPart: loaded.drawingOwnerPart } : {}),
		};
	if (loaded.layout) {
		diagram.layout = {
			uniqueId: loaded.layout.uniqueId,
			...(loaded.layout.family ? { family: loaded.layout.family } : {}),
			...(loaded.layout.rootAlgorithm ? { rootAlgorithm: loaded.layout.rootAlgorithm } : {}),
		};
	}
	if (loaded.colors?.uniqueId) diagram.colorsId = loaded.colors.uniqueId;
	if (loaded.quickStyle?.uniqueId) diagram.quickStyleId = loaded.quickStyle.uniqueId;
	if (loaded.data) diagram.nodes = diagramNodesInTreeOrder(loaded.data);
	if (loaded.drawing && loaded.drawing.shapes.length > 0) {
		diagram.drawing = loaded.drawing;
		diagram.rendering = loaded.generatedCache ? 'generated-drawing' : 'cached-drawing';
	} else {
		delete diagram.drawing;
		diagram.rendering = 'placeholder';
	}
	diagram.notice = diagramNotice(diagram.rendering);
}

/** Reads the parts of every diagram in `blocks` (body, headers, footers, notes) through `readText`. */
export async function resolveDocumentDiagrams(
	blocks: Block[],
	readText: (partName: string) => Promise<string | undefined>,
): Promise<void> {
	for (const diagram of diagramsIn(blocks)) await resolveDiagramParts(diagram, readText);
}
