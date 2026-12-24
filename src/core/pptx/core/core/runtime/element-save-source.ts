/**
 * The markup a save writes an element into.
 *
 * A save writes what the model says into the markup the element was read from. That markup is
 * shared: every undo step of the element has it, and so has each copy made of it (`clone-utils`).
 * What the model cannot say (the crop of a cell's picture, the runs of a cell) is only in there, so
 * an undo after a save could not bring it back, and an object and its copy were written into one
 * node: both ended up in the place of the last one, under one id.
 *
 * Each element of a slide that is written therefore gets markup of its own first, and keeps it.
 *
 * @module element-save-source
 */
import { guidFrom, seededIdSource } from '../../../../opc/reproducible';
import type { PptxElement, XmlObject } from '../../types';
import { findCnvPrNode, visitXmlObjects } from '../../utils/shape-ids';
import { xmlChild, xmlChildren } from '../../utils/xml-access';
import type { EnvelopeCopies } from './element-relationship-ids';
import { alternateContentBlocks, newShapeFallbacks, packageSaveCopy } from './package-save-copy';

/** What has been given out so far, for one shape tree. */
interface Given {
	readonly elements: Set<PptxElement>;
	/** Markup that an element before this one has. */
	readonly taken: Set<XmlObject>;
	readonly elementIds: Set<string>;
	readonly shapeIds: Set<string>;
	readonly creationIds: Set<string>;
	readonly envelopes: EnvelopeCopies;
}

/** The members of a group are written from their own markup, never from the group's. */
function copyMarkup(raw: XmlObject, group: boolean): XmlObject {
	if (!group) return packageSaveCopy(raw);
	const copy = { ...raw };
	for (const key of ['p:nvGrpSpPr', 'p:grpSpPr', 'p:extLst']) {
		if (copy[key] !== undefined) copy[key] = packageSaveCopy(copy[key]);
	}
	const block = alternateContentBlocks.get(raw);
	if (block) alternateContentBlocks.set(copy, block);
	return copy;
}

/** The alternatives of a shape are written too. Shapes that share one set of them still do after. */
function copyEnvelope(raw: XmlObject, envelopes: EnvelopeCopies): void {
	const block = alternateContentBlocks.get(raw);
	if (!block) return;
	const several = block.childRefs.length > 1;
	const copy = (several && envelopes.get(block)) || {
		...block,
		rawAc: packageSaveCopy(block.rawAc),
	};
	if (several) envelopes.set(block, copy);
	alternateContentBlocks.set(raw, copy);
}

function creationIdNode(raw: XmlObject): XmlObject | undefined {
	for (const extension of xmlChildren(xmlChild(findCnvPrNode(raw), 'a:extLst'), 'a:ext')) {
		const node = xmlChild(extension, 'a16:creationId');
		if (node?.['@_id']) return node;
	}
	return undefined;
}

/** The same input gives the same id: everybody in a room saves the same file. */
function creationIdOfCopy(original: string, seen: ReadonlySet<string>): string {
	let seed = 0;
	for (const char of original) seed = (Math.imul(seed, 31) + char.charCodeAt(0)) >>> 0;
	const ids = seededIdSource(seed);
	let id = guidFrom(ids);
	while (seen.has(id)) id = guidFrom(ids);
	return id;
}

function mintUniqueId(base: string, seen: ReadonlySet<string>): string {
	let n = 1;
	let candidate = `${base}_copy_${n}`;
	while (seen.has(candidate)) {
		n += 1;
		candidate = `${base}_copy_${n}`;
	}
	return candidate;
}

/**
 * Renews duplicated member ids inside a copied group whose children still carry the original
 * group's ids, and points connectors inside that copied group at the copied members instead of
 * the original group's shapes.
 */
function renewCopiedGroupMembers(children: readonly PptxElement[], given: Given): PptxElement[] {
	const idMap = new Map<string, string>();
	const shapeIdMap = new Map<string, string>();
	const cloneAndRenew = (items: readonly PptxElement[]): PptxElement[] =>
		items.map((child) => {
			const copy = { ...child } as PptxElement;
			const oldId = copy.id;
			if (given.elements.has(child) || given.elementIds.has(oldId)) {
				const freshId = mintUniqueId(oldId, given.elementIds);
				idMap.set(oldId, freshId);
				if (copy.shapeId !== undefined) {
					shapeIdMap.set(copy.shapeId, freshId);
					delete copy.shapeId;
				}
				copy.id = freshId;
			}
			if (copy.type === 'group') {
				copy.children = cloneAndRenew(copy.children);
			}
			return copy;
		});
	const renewed = cloneAndRenew(children);
	if (idMap.size === 0) return renewed;
	const resolveTarget = (id: string) => idMap.get(id) ?? shapeIdMap.get(id);
	const rebind = (items: readonly PptxElement[]): void => {
		for (const item of items) {
			if (item.type === 'connector' && item.shapeStyle) {
				const start = item.shapeStyle.connectorStartConnection;
				const end = item.shapeStyle.connectorEndConnection;
				const nextStart = start?.shapeId ? resolveTarget(start.shapeId) : undefined;
				const nextEnd = end?.shapeId ? resolveTarget(end.shapeId) : undefined;
				if (nextStart !== undefined || nextEnd !== undefined) {
					item.shapeStyle = {
						...item.shapeStyle,
						...(nextStart !== undefined && start
							? { connectorStartConnection: { ...start, shapeId: nextStart } }
							: {}),
						...(nextEnd !== undefined && end
							? { connectorEndConnection: { ...end, shapeId: nextEnd } }
							: {}),
					};
				}
			} else if (item.type === 'group') {
				rebind(item.children);
			}
		}
	};
	rebind(renewed);
	return renewed;
}

function giveMarkup(element: PptxElement, given: Given, byNode: boolean): void {
	given.elements.add(element);
	given.elementIds.add(element.id);
	const original = element.rawXml as XmlObject | undefined;
	if (original) {
		const shared = given.taken.has(original);
		given.taken.add(original);
		if (!byNode || shared || element.type === 'table') {
			const raw = copyMarkup(original, element.type === 'group');
			copyEnvelope(raw, given.envelopes);
			element.rawXml = raw;
		}
		const creation = creationIdNode(element.rawXml as XmlObject);
		const id = creation && String(creation['@_id']).toUpperCase();
		const repeated = id !== undefined && given.creationIds.has(id);
		// A copy made with the id of its original: the save numbers it anew, and the effects and
		// connectors of the original stay where they are. In a room the two no longer share a node.
		if ((shared || repeated) && given.shapeIds.has(element.shapeId ?? '')) delete element.shapeId;
		if (creation && repeated) creation['@_id'] = creationIdOfCopy(id, given.creationIds);
		if (creation) given.creationIds.add(String(creation['@_id']).toUpperCase());
	}
	if (element.shapeId !== undefined) given.shapeIds.add(element.shapeId);
	if (element.type === 'zoom') {
		for (const target of element.summaryTargets ?? [])
			if (target.rawXml) target.rawXml = packageSaveCopy(target.rawXml);
	}
	if (element.type === 'group') {
		// A group copied without renewing its members (`{ ...group, id }` or structuredClone)
		// still carries the original members' ids: give the copied members fresh ids and rebind
		// any connector inside the copied group to its own copied shapes.
		const hasRepeatedMembers = (items: readonly PptxElement[]): boolean =>
			items.some(
				(child) =>
					given.elements.has(child) ||
					given.elementIds.has(child.id) ||
					(child.type === 'group' && hasRepeatedMembers(child.children)),
			);
		if (hasRepeatedMembers(element.children)) {
			element.children = renewCopiedGroupMembers(element.children, given);
		}
		for (const child of element.children) giveMarkup(child, given, false);
	}
}

/**
 * Give the elements that are written into one part markup of their own, before anything reads their
 * ids. With `byNode`, for a layout or master, an element keeps the node it has unless an element
 * before it has it too: the slides that show the shape find it by that node. A table does not: what
 * it would lose is more, and it can be found by its id and name.
 */
export function giveElementsOwnMarkup(elements: readonly PptxElement[], byNode = false): void {
	const given: Given = {
		elements: new Set(),
		taken: new Set(),
		elementIds: new Set(),
		shapeIds: new Set(),
		creationIds: new Set(),
		envelopes: new Map(),
	};
	for (const element of elements) giveMarkup(element, given, byNode);
}

/** Write a shape's id in the file, also where its alternatives for older readers name it. */
export function writeShapeId(shape: XmlObject, id: string): void {
	const properties = findCnvPrNode(shape);
	if (!properties) return;
	const previous = String(properties['@_id'] ?? '');
	if (previous === id) return;
	properties['@_id'] = id;
	const block = alternateContentBlocks.get(shape);
	// Shapes that share their alternatives: which of them the id is of is not known.
	const alternatives = block?.childRefs.length === 1 ? block.rawAc : newShapeFallbacks.get(shape);
	visitXmlObjects(alternatives, (node, tag) => {
		if (/^(?:p|p14):cNvPr$/u.test(tag) && String(node['@_id'] ?? '') === previous)
			node['@_id'] = id;
	});
}
