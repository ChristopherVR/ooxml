import { NS, parseXml } from '../xml/index';
import { nextRelationshipId } from '../opc/relationships';
import { decodePath } from './package-common';

/** Reserve all existing and declared names regardless of their extension. */
export function partStems(parts: ReadonlyMap<string, unknown>, types: Element): Set<string> {
	const stems = new Set<string>();
	const add = (name: string) => {
		const normalized = decodePath(name).toLowerCase();
		const dot = normalized.indexOf('.', normalized.lastIndexOf('/') + 1);
		if (dot >= 0) stems.add(normalized.slice(0, dot));
	};
	for (const name of parts.keys()) add(name);
	for (const node of Array.from(types.getElementsByTagNameNS(types.namespaceURI, 'Override'))) {
		const name = node.getAttribute('PartName');
		if (name?.startsWith('/')) add(name.slice(1));
	}
	return stems;
}

export function reservePart(
	stems: Set<string>,
	directory: string,
	base: string,
	extension: string,
	start = 0,
	check?: () => void,
): string {
	for (let i = start; ; i++) {
		check?.();
		const stem = `${directory}${base}${i || ''}`;
		const lower = stem.toLowerCase();
		if (stems.has(lower)) continue;
		stems.add(lower);
		return `${stem}.${extension}`;
	}
}

/** Declare `extension` as `contentType`: a Default, or an Override when it already means another type. */
export function declareType(
	types: Element,
	extension: string,
	contentType: string,
	partName: string,
) {
	const defaults = Array.from(types.getElementsByTagNameNS(types.namespaceURI, 'Default'));
	const declared = defaults.find(
		(node) => node.getAttribute('Extension')?.toLowerCase() === extension,
	);
	if (declared?.getAttribute('ContentType') === contentType) return;
	const entry = types.ownerDocument!.createElementNS(
		types.namespaceURI,
		declared ? 'Override' : 'Default',
	);
	if (declared) entry.setAttribute('PartName', `/${partName}`);
	else entry.setAttribute('Extension', extension);
	entry.setAttribute('ContentType', contentType);
	// Defaults precede overrides in native packages.
	types.insertBefore(entry, declared ? null : (types.firstElementChild ?? null));
}

export function appendRelationship(rels: Element, type: string, target: string): string {
	const ids = new Set(
		Array.from(
			rels.getElementsByTagNameNS(rels.namespaceURI, 'Relationship'),
			(node) => node.getAttribute('Id') ?? '',
		),
	);
	// An SVG left behind by its picture (`svg-original.ts`) would be drawn over a new one.
	for (const taken of [...ids]) if (/Svg$/.test(taken)) ids.add(taken.slice(0, -3));
	const id = nextRelationshipId(ids);
	const relationship = rels.ownerDocument!.createElementNS(rels.namespaceURI, 'Relationship');
	relationship.setAttribute('Id', id);
	relationship.setAttribute('Type', type);
	relationship.setAttribute('Target', target);
	rels.appendChild(relationship);
	return id;
}
export function cloneRoot(root: Element): Element {
	return (root.ownerDocument!.cloneNode(true) as Document).documentElement;
}

export function emptyRelationships(): Element {
	return parseXml(`<Relationships xmlns="${NS.rels}"/>`).documentElement;
}

export async function editRelationships(
	pkg: { readXml(part: string, root: string): Promise<Element> },
	parts: ReadonlyMap<string, unknown>,
	path: string,
): Promise<Element> {
	return parts.has(path)
		? cloneRoot(await pkg.readXml(path, 'Relationships'))
		: emptyRelationships();
}
