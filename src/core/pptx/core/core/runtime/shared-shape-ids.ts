import type { PptxElement, XmlObject } from '../../types';
import type { AlternateContentBlock } from '../../utils';
import { findCnvPrNode, parseShapeId, visitXmlObjects } from '../../utils/shape-ids';
import { shapeTreeIds } from '../../services/animation-raw-timing-prune';
import { ShapeIdAllocator } from '../builders/PptxShapeIdValidator';

/** Renumbers what an envelope declares under a shared id, for its other branch to stay a twin. */
function renumberEnvelope(envelope: XmlObject, ids: ReadonlyMap<string, string>): void {
	visitXmlObjects(envelope, (node, tag) => {
		if (!tag.endsWith(':cNvPr')) return;
		const fresh = ids.get(String(node['@_id'] ?? '').trim());
		if (fresh !== undefined) node['@_id'] = fresh;
	});
}

/**
 * Gives every loaded object an id (`p:cNvPr/@id`) of its own.
 *
 * Files written by other programs can declare one id for several objects. Everything that names an
 * object by its id (an animation, a connector's end, a later save) would then find one of them by
 * accident. This decides it once, as PowerPoint 16 does on opening such a file (measured through its
 * object model, 9 slides): the first object on the slide itself keeps the id, and before the
 * contents of a group count its surroundings and the groups after it. References are not touched,
 * so they name the object that kept it.
 *
 * `elements` are in document order and hold the nodes of `spTree`, which are changed in place.
 * An id that is no valid one is left to the save.
 *
 * @returns How many objects got a new id.
 */
export function settleSharedShapeIds(
	elements: readonly PptxElement[],
	spTree: XmlObject,
	envelopes: { get(node: XmlObject): AlternateContentBlock | undefined },
): number {
	interface Level {
		elements: readonly PptxElement[];
		envelope?: XmlObject | undefined;
	}
	const kept = new Set<number>();
	const shared: { element: PptxElement; envelope?: XmlObject | undefined }[] = [];
	const levels: Level[] = [{ elements }];
	for (let level = levels.pop(); level; level = levels.pop()) {
		for (const element of level.elements) {
			const raw = element.rawXml as XmlObject | undefined;
			const envelope = (raw && envelopes.get(raw)?.rawAc) ?? level.envelope;
			const id = parseShapeId(findCnvPrNode(raw)?.['@_id']);
			if (id !== undefined) {
				if (kept.has(id)) shared.push({ element, envelope });
				kept.add(id);
			}
			if (element.type === 'group') levels.push({ elements: element.children, envelope });
		}
	}
	if (shared.length === 0) return 0;

	const used = new Set(kept);
	const inEnvelopes = new Map<XmlObject, Map<string, string>>();
	for (const { envelope } of shared) if (envelope) inEnvelopes.set(envelope, new Map());
	for (const tree of [spTree, ...inEnvelopes.keys()])
		for (const raw of shapeTreeIds(tree).all) {
			const id = parseShapeId(raw);
			if (id !== undefined) used.add(id);
		}
	let highest = 0;
	for (const id of used) highest = Math.max(highest, id);
	const allocator = new ShapeIdAllocator(used, highest);
	for (const { element, envelope } of shared) {
		const node = findCnvPrNode(element.rawXml as XmlObject | undefined)!;
		const old = String(node['@_id']).trim();
		const fresh = String(allocator.next());
		node['@_id'] = fresh;
		if (element.shapeId !== undefined) element.shapeId = fresh;
		if (envelope) inEnvelopes.get(envelope)?.set(old, fresh);
	}
	for (const [envelope, ids] of inEnvelopes) renumberEnvelope(envelope, ids);
	return shared.length;
}
