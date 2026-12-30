/**
 * What PowerPoint needs of the presentation points that `buildGeneratedDiagramCache` leaves behind.
 * Measured: it drops the saved drawing of a diagram with a point made for a shape it does not hold,
 * cannot select a shape whose point hangs nowhere, and lays a resized diagram out from the tree it
 * finds. Word and Excel restart the tree in the shared data writer, even without a drawing.
 */
import { NS, buildXml, children } from '../../xml/index';
import { diagramStructure, readPresentationTree } from './presentation-tree';

/**
 * The data part without the points this save added for no shape of `drawingXml`, with a place for
 * every other point, and with its tree made anew when the nodes moved since `sourceXml`.
 */
export function withPlacedPresentation(
	dataXml: string,
	drawingXml: string,
	sourceXml: string,
	createModelId: () => string,
): string {
	const holds = (xml: string, id: string) => xml.includes(`"${id}"`);
	const found = readPresentationTree(dataXml);
	if (!found) return dataXml;
	const unused = found.presentations.filter(
		({ id, owner }) =>
			owner !== found.docId && id && !holds(drawingXml, id) && !holds(sourceXml, id),
	);
	let placedXml = dataXml;
	if (unused.length > 0) {
		const ids = new Set(unused.map(({ id }) => id));
		for (const { element } of unused) element.parentNode?.removeChild(element);
		for (const list of children(found.doc.documentElement, 'cxnLst', NS.dgm))
			for (const edge of children(list, 'cxn', NS.dgm))
				if (ids.has(edge.getAttribute('destId') ?? '')) list.removeChild(edge);
		placedXml = buildXml(found.doc);
	}
	const tree = unused.length > 0 ? readPresentationTree(placedXml) : found;
	if (!tree) return placedXml;
	const moved = diagramStructure(sourceXml) !== diagramStructure(placedXml);
	return (moved || tree.hasUnplaced()) && tree.restart(createModelId)
		? buildXml(tree.doc)
		: placedXml;
}
