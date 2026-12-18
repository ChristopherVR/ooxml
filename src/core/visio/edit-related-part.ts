import { NS, parseXml } from '../xml/index';
import { relationshipsPartFor, resolvePartPath } from '../opc/relationships';
import type { EditVsdxResult } from './edit';
import { openEditablePackage, writeEditedPackage } from './edit-package';
import { appendRelationship, cloneRoot, editRelationships } from './edit-part-metadata';
import { serializeEditedXml } from './edit-text';
import type { VisioPackage } from './package';
import { decodePath, fail, type VisioPackageLimits } from './package-common';
import { related, visioXml } from './parts';
import { children, VISIO_NS } from './sheet';

/** What an edit of one part of the drawing works with. */
export interface RelatedPartEdit {
	pkg: VisioPackage;
	parts: Map<string, Uint8Array>;
	limits: VisioPackageLimits;
	maxOutput: number;
	deadline: number;
	check: () => void;
}
/** A part the document relates once, such as `comments.xml` or `validation.xml`. */
export interface RelatedPartKind {
	/** The relationship name, which is also the part's base name. */
	name: string;
	/** The root element, and the empty content of a new part. */
	root: string;
	empty: string;
	contentType: string;
	relationship: string;
	label: string;
}
export interface RelatedPart {
	path: string;
	/** A private copy: change it, then pass the part to `writeRelatedPart`. */
	root: Element;
	created: boolean;
	documentPart: string;
	types: Element;
}

/** The document's part of this kind, else a new one under a free `visio/<name>*.xml`. */
export async function openRelatedPart(
	{ pkg, parts }: RelatedPartEdit,
	kind: RelatedPartKind,
): Promise<RelatedPart> {
	const documentPart = (await related(pkg, '', 'document'))!;
	const types = cloneRoot(await pkg.readXml('[Content_Types].xml', 'Types'));
	const path = await related(pkg, documentPart, kind.name, false);
	if (path) {
		const root = cloneRoot(await visioXml(pkg, path, kind.root));
		return { path, root, created: false, documentPart, types };
	}
	const taken = new Set([...parts.keys()].map((name) => decodePath(name).toLowerCase()));
	for (const node of children(types, 'Override')) {
		const name = node.getAttribute('PartName');
		if (name?.startsWith('/')) taken.add(decodePath(name.slice(1)).toLowerCase());
	}
	let index = 0;
	let target = `${kind.name}.xml`;
	while (taken.has(resolvePartPath(documentPart, target).toLowerCase()))
		target = `${kind.name}${++index}.xml`;
	const root = parseXml(
		`<${kind.root} xmlns="${VISIO_NS}" xmlns:r="${NS.r}">${kind.empty}</${kind.root}>`,
	).documentElement;
	return { path: resolvePartPath(documentPart, target), root, created: true, documentPart, types };
}

/** Writes the changed part, relating a new one, and proves the saved package still opens. */
export async function writeRelatedPart(
	{ pkg, parts, limits, maxOutput, deadline, check }: RelatedPartEdit,
	kind: RelatedPartKind,
	{ path, root, created, documentPart, types }: RelatedPart,
	diagnostics: EditVsdxResult['diagnostics'],
): Promise<EditVsdxResult> {
	const dirty = new Map<string, Element>([[path, root]]);
	if (created) {
		const relsPart = relationshipsPartFor(documentPart);
		const rels = await editRelationships(pkg, parts, relsPart);
		appendRelationship(rels, kind.relationship, path.slice(path.lastIndexOf('/') + 1));
		const override = types.ownerDocument!.createElementNS(types.namespaceURI, 'Override');
		override.setAttribute('PartName', `/${path}`);
		override.setAttribute('ContentType', kind.contentType);
		types.appendChild(override);
		dirty.set(relsPart, rels).set('[Content_Types].xml', types);
		if (new Set([...parts.keys(), ...dirty.keys()]).size > limits.maxEntries)
			fail('LIMIT_ENTRIES', `Adding ${kind.label} exceeds the package entry limit.`);
	}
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
	if ((await related(verified.pkg, documentPart, kind.name, false)) !== path)
		fail('INVALID_RELATIONSHIP', `The ${kind.name} part was not related once.`);
	await visioXml(verified.pkg, path, kind.root);
	check();
	return { bytes, changedParts: [...dirty.keys()], diagnostics };
}
