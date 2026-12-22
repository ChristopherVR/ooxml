import type { VisioGeometryEdit } from './edit-commands';
import { admitted, cells, numeric, protectedShape } from './edit-geometry-admission';
import { fail } from './package-common';
import { assertVisioShapesUnreferenced, freezeVisioCells } from './edit-recalculate';
import { releaseDeletedGlue } from './edit-connector';
import { releaseStencilGlue } from './edit-instance-delete';
import { pageShapes, shapeIds } from './edit-instance-shape';
import { pruneContainerReferences } from './edit-container-members';
import { attribute, children, VISIO_NS, VISIO_LEGACY_NS } from './sheet';

export type VisioShapeDelete = Extract<VisioGeometryEdit, { type: 'delete-shape' }>;

/**
 * A group drawn here goes with its members, as Visio deletes it: every shape in it and the glue
 * between them. A member that is itself protected against deletion keeps the group.
 */
function localGroupTree(root: Element, shapeId: string, check: () => void) {
	const matches = pageShapes(root).filter((shape) => attribute(shape, 'ID') === shapeId);
	const group = matches[0];
	if (
		matches.length !== 1 ||
		attribute(group, 'Type') !== 'Group' ||
		group!.hasAttribute('Master') ||
		group!.hasAttribute('MasterShape') ||
		['1', 'true'].includes(attribute(group, 'Del') ?? '') ||
		!children(group, 'Shapes').length
	)
		return undefined;
	const ids = new Set<string>();
	const pending = [group!];
	while (pending.length) {
		check();
		const shape = pending.pop()!;
		const id = attribute(shape, 'ID');
		if (!id || ids.has(id))
			fail('UNSUPPORTED_GEOMETRY_EDIT', 'A shape in the group has no sheet ID of its own.');
		ids.add(id);
		if (numeric(cells(shape).get('LockDelete'), 0) !== 0)
			fail('EDIT_PROTECTED_CELL', 'LockDelete prevents this operation.');
		for (const container of children(shape, 'Shapes'))
			pending.push(...children(container, 'Shape'));
	}
	return { group: group!, ids };
}
const nestedShapes = (shape: Element) =>
	Array.from(shape.getElementsByTagName('*')).filter(
		(node) =>
			(node.namespaceURI === VISIO_NS || node.namespaceURI === VISIO_LEGACY_NS) &&
			node.localName === 'Shape',
	).length;

/** Pure deletion transactions remove reference-closed local leaves after complete admission.
 * Retained formulas and caches are unchanged. `instances` are stencil shapes the caller proved
 * deletable (`admitInstanceDeletes`): they go whole, sub-shapes included, and a stencil connector
 * glued to a deleted shape is released as Visio releases it.
 */
export function deleteVisioShapes(
	roots: ReadonlyMap<string, Element>,
	document: Element,
	edits: readonly VisioShapeDelete[],
	check: () => void,
	instances: ReadonlySet<Element> = new Set(),
): readonly string[] {
	const removed = new Map<string, Set<string>>();
	const shapes: Element[] = [];
	for (const edit of edits) {
		check();
		const ids = removed.get(edit.pageId) ?? new Set<string>();
		if (ids.has(edit.shapeId)) fail('INVALID_EDIT', 'A deletion target must occur only once.');
		ids.add(edit.shapeId);
		removed.set(edit.pageId, ids);
		const root = roots.get(edit.pageId);
		if (!root) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
		const instance = pageShapes(root).find(
			(shape) => attribute(shape, 'ID') === edit.shapeId && instances.has(shape),
		);
		if (instance) {
			for (const id of shapeIds(instance)) ids.add(id);
			shapes.push(instance);
			continue;
		}
		const tree = localGroupTree(root, edit.shapeId, check);
		const shape = tree?.group ?? admitted(root, edit.shapeId, undefined, undefined, 'delete');
		for (const id of tree?.ids ?? []) ids.add(id);
		if (nestedShapes(shape) !== (tree ? tree.ids.size - 1 : 0))
			fail(
				'UNSUPPORTED_GEOMETRY_EDIT',
				'Nested shape identities cannot be removed as a local leaf.',
			);
		protectedShape(shape, document);
		if (numeric(cells(shape).get('LockDelete'), 0) !== 0)
			fail('EDIT_PROTECTED_CELL', 'LockDelete prevents this operation.');
		shapes.push(shape);
	}
	releaseStencilGlue(roots, removed);
	releaseDeletedGlue(roots, removed);
	const frozen = assertVisioShapesUnreferenced(roots, removed, { check, freeze: true });
	// No mutation occurs until every target and every retained dependency has been proved.
	check();
	for (const shape of shapes) shape.parentNode!.removeChild(shape);
	// Containers and members no longer point at what was removed.
	for (const [pageId, ids] of removed) pruneContainerReferences(roots.get(pageId)!, ids);
	freezeVisioCells(frozen);
	// Visio writes no Connects element once the last glue is gone.
	for (const pageId of removed.keys())
		for (const container of children(roots.get(pageId)!, 'Connects'))
			if (!children(container, 'Connect').length) container.parentNode!.removeChild(container);
	return [...removed.keys()];
}
