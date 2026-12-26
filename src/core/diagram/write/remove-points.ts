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
	const foreign = new Set<string>();
	for (const edge of edges()) {
		if (typeOf(edge) === 'parOf')
			for (const name of ['parTransId', 'sibTransId']) used.add(attribute(edge, name));
		else if (!['presOf', 'presParOf'].includes(typeOf(edge)))
			for (const name of ['srcId', 'destId']) foreign.add(attribute(edge, name));
	}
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
 * The data part without the content points that are not in `kept`, and without what belonged only to
 * them. The same string when every content point stays.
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
			.filter((id) => id && !kept.has(id)),
	);
	if (removed.size === 0) return dataXml;
	removeDiagramPoints(ptLst, cxnLst, removed);
	return buildXml(doc);
}
