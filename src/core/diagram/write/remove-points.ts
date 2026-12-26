/**
 * Taking content nodes out of a diagram data part with everything that was there for them alone:
 * the point, the `parOf` edge that hung it under its parent and that edge's transitions, the
 * presentation points laid out for any of these, and the edges of what is gone. A point something
 * else still refers to stays, and so does anything of a kind this module does not know. A child of
 * a removed node keeps its own edge, transitions and presentation; the caller gives it a new parent.
 */
import { NS, buildXml, elements, first, parseXml, type XmlElement } from '../../xml/index';

const CONTENT_TYPES = new Set(['', 'node', 'asst']);
const attribute = (element: XmlElement, name: string): string => element.getAttribute(name) ?? '';
const named = (list: XmlElement, name: string): XmlElement[] =>
	elements(list).filter((item) => item.localName === name && item.namespaceURI === NS.dgm);

const isPresentationEdge = (edge: XmlElement): boolean =>
	['presOf', 'presParOf'].includes(attribute(edge, 'type'));

/** The points a connection of a kind this module does not know refers to. */
function foreignEnds(edges: readonly XmlElement[]): Set<string> {
	return new Set(
		edges
			.filter(
				(edge) => !isPresentationEdge(edge) && (attribute(edge, 'type') || 'parOf') !== 'parOf',
			)
			.flatMap((edge) => [attribute(edge, 'srcId'), attribute(edge, 'destId')]),
	);
}

/** Removes the content points `removed` names from the lists of a data model. */
export function removeDiagramPoints(
	ptLst: XmlElement,
	cxnLst: XmlElement,
	removed: ReadonlySet<string>,
): void {
	if (removed.size === 0) return;
	const points = named(ptLst, 'pt');
	const edges = () => named(cxnLst, 'cxn');
	const typeOf = (edge: XmlElement) => attribute(edge, 'type') || 'parOf';

	const gone = new Set(removed);
	const transitions = new Set<string>();
	for (const edge of edges()) {
		if (typeOf(edge) !== 'parOf' || !removed.has(attribute(edge, 'destId'))) continue;
		const id = attribute(edge, 'modelId');
		for (const name of ['parTransId', 'sibTransId']) transitions.add(attribute(edge, name));
		for (const point of points)
			if (id && attribute(point, 'cxnId') === id) transitions.add(attribute(point, 'modelId'));
		cxnLst.removeChild(edge);
	}
	// What an edge that stays still names is not the removed node's alone.
	const used = new Set<string>();
	const foreign = foreignEnds(edges());
	for (const edge of edges())
		if (typeOf(edge) === 'parOf')
			for (const name of ['parTransId', 'sibTransId']) used.add(attribute(edge, name));
	for (const point of points) {
		const id = attribute(point, 'modelId');
		if (
			transitions.has(id) &&
			['parTrans', 'sibTrans'].includes(attribute(point, 'type')) &&
			!used.has(id) &&
			!foreign.has(id)
		)
			gone.add(id);
	}
	for (const point of points) {
		const owner = first(point, 'prSet', NS.dgm)?.getAttribute('presAssocID');
		const id = attribute(point, 'modelId');
		if (attribute(point, 'type') === 'pres' && owner && gone.has(owner) && !foreign.has(id))
			gone.add(id);
	}

	const parents = new Map<string, string>();
	const next = new Map<string, number>();
	for (const edge of edges()) {
		if (typeOf(edge) !== 'presParOf') continue;
		const source = attribute(edge, 'srcId');
		parents.set(attribute(edge, 'destId'), source);
		next.set(source, Math.max(next.get(source) ?? 0, Number(attribute(edge, 'srcOrd')) + 1 || 0));
	}
	for (const edge of edges()) {
		const type = typeOf(edge);
		if (type !== 'presOf' && type !== 'presParOf') continue;
		const source = attribute(edge, 'srcId');
		const dest = attribute(edge, 'destId');
		if (!gone.has(source) && !gone.has(dest)) continue;
		// A presentation point that stays moves to the nearest one that stays above it.
		let above = type === 'presParOf' && !gone.has(dest) ? parents.get(source) : undefined;
		for (const seen = new Set<string>(); above && gone.has(above) && !seen.has(above);) {
			seen.add(above);
			above = parents.get(above);
		}
		if (above && !gone.has(above)) {
			const order = next.get(above) ?? 0;
			next.set(above, order + 1);
			edge.setAttribute('srcId', above);
			edge.setAttribute('srcOrd', String(order));
		} else cxnLst.removeChild(edge);
	}
	for (const point of points) if (gone.has(attribute(point, 'modelId'))) ptLst.removeChild(point);
}

/**
 * Removes every presentation point and its connections: they were made for the layout nodes of a
 * layout the diagram no longer has. PowerPoint does not use a saved drawing while the data part
 * still holds them, and lays the diagram out itself; Word and PowerPoint make their own.
 */
export function removeDiagramPresentation(ptLst: XmlElement, cxnLst: XmlElement): void {
	const edges = named(cxnLst, 'cxn');
	const foreign = foreignEnds(edges);
	for (const point of named(ptLst, 'pt'))
		if (attribute(point, 'type') === 'pres' && !foreign.has(attribute(point, 'modelId')))
			ptLst.removeChild(point);
	for (const edge of edges) if (isPresentationEdge(edge)) cxnLst.removeChild(edge);
}

/** The data part without its presentation points ({@link removeDiagramPresentation}). */
export function withoutDiagramPresentation(dataXml: string): string {
	const doc = parseXml(dataXml, { label: 'diagram data' });
	const ptLst = first(doc.documentElement, 'ptLst', NS.dgm);
	const cxnLst = first(doc.documentElement, 'cxnLst', NS.dgm);
	if (!ptLst || !cxnLst) return dataXml;
	removeDiagramPresentation(ptLst, cxnLst);
	return buildXml(doc);
}

/**
 * The data part without the content points that are not in `kept`, and without what belonged only to
 * them. The same string when every content point stays. `kept` holds ids without the spaces a file
 * may have around them, as the readers do.
 */
export function withoutDeletedDiagramNodes(dataXml: string, kept: ReadonlySet<string>): string {
	const doc = parseXml(dataXml, { label: 'diagram data' });
	const ptLst = first(doc.documentElement, 'ptLst', NS.dgm);
	const cxnLst = first(doc.documentElement, 'cxnLst', NS.dgm);
	if (!ptLst || !cxnLst) return dataXml;
	const removed = new Set(
		named(ptLst, 'pt')
			.filter((point) => CONTENT_TYPES.has(attribute(point, 'type')))
			.map((point) => attribute(point, 'modelId'))
			.filter((id) => id.trim() && !kept.has(id.trim())),
	);
	if (removed.size === 0) return dataXml;
	removeDiagramPoints(ptLst, cxnLst, removed);
	return buildXml(doc);
}
