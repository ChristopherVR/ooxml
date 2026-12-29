import { relativePartTarget } from '../opc/clone-part-graph';
import { appendRelationship, editRelationships } from './edit-part-metadata';
import { relationshipsPartFor, resolvePartPath } from '../opc/relationships';
import { VisioPackage } from './package';
import { fail, type VisioPackageLimits } from './package-common';
import { indexedPart, related, visioXml } from './parts';
import { referencedShapeIds } from './edit-shape-references';
import { attribute, children } from './sheet';
import { setCell } from './edit-geometry-cells';
import {
	gluedMasterLines,
	instanceConnections,
	isOneDimensional,
	masterGroupLayout,
} from './edit-master-instance-group';
import { createShape } from './edit-shape-create';
import { openEditablePackage, writeEditedPackage } from './edit-package';
import { serializeEditedXml } from './edit-text';
import type { EditVsdxResult } from './edit';
import type { VisioMasterInstanceEdit } from './edit-master-instance-commands';
import { dropStencilConnector } from './edit-stencil-connector-drop';
import { registerStencilShapes } from './edit-stencil-connector';
import { masterTemplate } from './edit-text-scope';
import {
	cacheMasterInstanceSize,
	masterInstanceLayers,
	nameMasterInstance,
} from './edit-master-instance-extras';

const MASTER_RELATIONSHIP = 'http://schemas.microsoft.com/visio/2010/relationships/master';
/** Sub-shapes of one instance; a larger group master is refused rather than half-instanced. */
const MAX_INSTANCE_SHAPES = 2_000;

function copy(root: Element): Element {
	return (root.ownerDocument!.cloneNode(true) as Document).documentElement;
}

const shapesOf = (parent: Element): Element[] =>
	children(parent, 'Shapes').flatMap((container) => children(container, 'Shape'));

const live = (parent: Element): Element[] =>
	shapesOf(parent).filter((member) => attribute(member, 'Del') !== '1');

/** Every shape ID on the page, at any depth. */
function pageIds(root: Element): Set<string> {
	const ids = new Set<string>();
	const pending = [root];
	while (pending.length) {
		const parent = pending.pop()!;
		for (const shape of shapesOf(parent)) {
			ids.add(attribute(shape, 'ID') ?? '');
			pending.push(shape);
		}
	}
	return ids;
}

/** Add the instance shape, its inherited sub-shapes and the page's relationship to the master. */
export async function editVsdxMasterInstance(
	pkg: VisioPackage,
	parts: Map<string, Uint8Array>,
	pages: ReadonlyMap<string, string>,
	edit: VisioMasterInstanceEdit,
	limits: VisioPackageLimits,
	maxOutput: number,
	deadline: number,
	check: () => void,
	/** Filled with what the caller needs to finish the drop: the master's layers and kind. */
	info?: { layers: string[]; group: boolean },
): Promise<EditVsdxResult> {
	const path = pages.get(edit.pageId);
	if (!path) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
	const documentPart = (await related(pkg, '', 'document'))!;
	const mastersPart = await related(pkg, documentPart, 'masters', false);
	const master = mastersPart
		? children(await visioXml(pkg, mastersPart, 'Masters'), 'Master').filter(
				(node) => attribute(node, 'ID') === edit.masterId,
			)
		: [];
	if (!mastersPart || master.length !== 1)
		fail('EDIT_TARGET_NOT_FOUND', 'The master does not belong to this drawing.');
	const masterPart = await indexedPart(pkg, mastersPart!, master[0]!, 'master');
	const contents = await visioXml(pkg, masterPart, 'MasterContents');
	const roots = shapesOf(contents).filter((shape) => attribute(shape, 'Del') !== '1');
	if (!roots.length) fail('UNSUPPORTED_MASTER_INSTANCE', 'The master has no shapes to drop.');
	const base = roots[0]!;
	// A connector master drops as a connector; among several shapes a line is a part of the group.
	const oneD = roots.length === 1 && isOneDimensional(base);
	if (!oneD && (edit.begin || edit.end))
		fail('INVALID_EDIT', 'Only a connector master takes ends.');
	for (const top of roots) {
		if (top.hasAttribute('Master') || top.hasAttribute('MasterShape'))
			fail('UNSUPPORTED_MASTER_INSTANCE', 'The master inherits another master.');
		const kind = attribute(top, 'Type') ?? 'Shape';
		if (kind !== 'Shape' && kind !== 'Group' && kind !== 'Foreign')
			fail('UNSUPPORTED_MASTER_INSTANCE', `A ${kind} master cannot be dropped.`);
		// The instance shows its master's picture; an embedded object belongs to one shape.
		if (children(top, 'ForeignData').some((data) => attribute(data, 'ForeignType') === 'Object'))
			fail(
				'UNSUPPORTED_MASTER_INSTANCE',
				'A master that holds an embedded object cannot be dropped.',
			);
	}
	// Several top-level shapes: Visio groups them, and the group names the master.
	const layout =
		roots.length > 1
			? masterGroupLayout(roots, edit.shapeId, gluedMasterLines(contents))
			: undefined;
	const type = layout ? 'Group' : (attribute(base, 'Type') ?? 'Shape');

	// A dangling Sheet.N! reference must not start resolving to a new shape.
	const referenced = await referencedShapeIds(pkg, edit.pageId, check);
	const root = copy(await visioXml(pkg, path!, 'PageContents'));
	const taken = pageIds(root);
	const claim = (id: string): string => {
		if (taken.has(id)) fail('INVALID_SHAPE_ID', 'Shape ID already exists.');
		if (referenced.has(id))
			fail('INVALID_SHAPE_ID', 'An existing formula already refers to the new shape ID.');
		taken.add(id);
		return id;
	};
	let next = Number(edit.shapeId);
	const fresh = (): string => {
		do next++;
		while (taken.has(String(next)) || referenced.has(String(next)));
		if (next > 2 ** 31) fail('INVALID_SHAPE_ID', 'The page has no free shape IDs.');
		return claim(String(next));
	};
	const shape = createShape(root, claim(edit.shapeId));
	shape.setAttribute('Type', type);
	shape.setAttribute('Master', edit.masterId);
	if (oneD) {
		// Shapes from the stencil are in the way of the line as drawn ones are.
		await registerStencilShapes(new Map([[edit.pageId, root]]), masterTemplate(pkg), check);
		dropStencilConnector(shape, base, edit, root);
	} else {
		setCell(shape, 'PinX', edit.x);
		setCell(shape, 'PinY', edit.y);
	}
	nameMasterInstance(root, shape, master[0]!);
	// One 2-D shape: its size is cached beside the pin (a group's follows its parts).
	if (!oneD && !layout && type !== 'Group') cacheMasterInstanceSize(shape, base);
	// A master without text gives its instance an empty text of its own, so the first character
	// or paragraph format has somewhere to go, as a drawn shape's has.
	if (!oneD && type === 'Shape' && !children(base, 'Text').length)
		shape.appendChild(root.ownerDocument!.createElementNS(root.namespaceURI, 'Text'));
	if (info) {
		info.layers = masterInstanceLayers(master[0]!, base);
		info.group = type === 'Group';
	}
	const node = (name: string) => root.ownerDocument!.createElementNS(root.namespaceURI, name);
	let count = 0;
	const sheets = new Map<string, string>();
	const inherit = (members: readonly Element[], to: Element): Element[] => {
		if (!members.length) return [];
		const container = node('Shapes');
		to.appendChild(container);
		return members.map((member) => {
			check();
			if (++count > MAX_INSTANCE_SHAPES)
				fail('UNSUPPORTED_MASTER_INSTANCE', 'The master has too many sub-shapes to drop.');
			const id = attribute(member, 'ID');
			if (!id || member.hasAttribute('Master'))
				fail('UNSUPPORTED_MASTER_INSTANCE', 'The master nests another master.');
			const child = node('Shape');
			sheets.set(id!, fresh());
			child.setAttribute('ID', sheets.get(id!)!);
			child.setAttribute('Type', attribute(member, 'Type') ?? 'Shape');
			child.setAttribute('MasterShape', id!);
			container.appendChild(child);
			inherit(live(member), child);
			return child;
		});
	};
	if (layout) {
		setCell(shape, 'Width', layout.width);
		setCell(shape, 'Height', layout.height);
		setCell(shape, 'LocPinX', layout.width / 2, 'Width*0.5');
		setCell(shape, 'LocPinY', layout.height / 2, 'Height*0.5');
		for (const name of ['Angle', 'FlipX', 'FlipY', 'ResizeMode']) setCell(shape, name, 0);
		inherit(roots, shape).forEach((child, index) => {
			for (const { name, value, formula } of layout.parts[index]!.cells)
				setCell(child, name, value, formula);
		});
	} else inherit(live(base), shape);
	instanceConnections(contents, root, sheets);

	const relsPart = relationshipsPartFor(path!);
	const rels = await editRelationships(pkg, parts, relsPart);
	const existing = Array.from(rels.getElementsByTagNameNS(rels.namespaceURI, 'Relationship'));
	const linked = existing.some(
		(rel) =>
			rel.getAttribute('Type') === MASTER_RELATIONSHIP &&
			rel.getAttribute('TargetMode') !== 'External' &&
			resolvePartPath(path!, rel.getAttribute('Target') ?? '') === masterPart,
	);
	const dirty = new Map<string, Element>([[path!, root]]);
	if (!linked) {
		appendRelationship(rels, MASTER_RELATIONSHIP, relativePartTarget(path!, masterPart));
		dirty.set(relsPart, rels);
	}
	if (new Set([...parts.keys(), ...dirty.keys()]).size > limits.maxEntries)
		fail('LIMIT_ENTRIES', 'The edit exceeds the package entry limit.');
	let total = [...parts.values()].reduce((sum, bytes) => sum + bytes.length, 0);
	let nodes = 0;
	for (const [name, xml] of dirty) {
		const serialized = serializeEditedXml(xml, limits, check);
		nodes += serialized.nodes;
		if (nodes > limits.maxTotalXmlNodes)
			fail('LIMIT_XML_TOTAL', 'Edited XML node total exceeds limit.');
		total += serialized.bytes.length - (parts.get(name)?.length ?? 0);
		if (total > limits.maxTotalBytes) fail('LIMIT_TOTAL', 'Edited package total exceeds limit.');
		parts.set(name, serialized.bytes);
	}
	const bytes = await writeEditedPackage(parts, maxOutput, deadline, check);
	const verified = await openEditablePackage(
		bytes,
		{ ...limits, maxInputBytes: maxOutput, maxRuntimeMs: Math.max(1, deadline - Date.now()) },
		check,
	);
	await visioXml(verified.pkg, path!, 'PageContents');
	check();
	return { bytes, changedParts: [...dirty.keys()], diagnostics: [] };
}
