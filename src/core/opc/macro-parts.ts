import { elements, parseXml } from '../xml/index';
import { normalizeNamespaceUri } from '../xml/strict-namespace-map';
import { contentTypeForPart } from './content-types';
import { partNameKey } from './part-names';
import { RELATIONSHIP_TYPES } from './relationship-types';
import {
	parseRelationshipsPart,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
} from './relationships';
import { RIBBONS } from './ribbon-types';
import { contentTypeKey } from './vba-content-types';
import {
	PackageNameIndex,
	readContentTypes,
	type VbaPackageInfo,
	type VbaPackageReader,
} from './vba-part';

export async function ribbonLinks(reader: VbaPackageReader, index: PackageNameIndex) {
	const root = index.find('_rels/.rels');
	const xml = root && (await reader.text(root));
	return xml &&
		elements(parseXml(xml).documentElement).some((node) =>
			RIBBONS.has(node.getAttribute('Type') ?? ''),
		)
		? parseRelationshipsPart(xml).filter((link) => RIBBONS.has(link.type))
		: [];
}

/** The package root references RibbonX implicitly. Its relationship ID can
 * change when a writer rebuilds the root. The ribbon's own image IDs are
 * referenced by the markup and must keep pointing at the same pictures. */
export async function macroParts(reader: VbaPackageReader, info: VbaPackageInfo) {
	const index = new PackageNameIndex(reader.names);
	const ribbons = await ribbonLinks(reader, index);
	const parts = new Set([...info.relatedParts, ...info.macroSheetParts]);
	if (info.partName) parts.add(info.partName);
	const ribbonParts = new Set<string>();
	const ribbonBindings = new Set<string>();
	if (!parts.size && !ribbons.length) return { parts, ribbonParts, ribbonBindings, metadata: '' };
	const types = await readContentTypes(reader);
	const links: string[] = [];
	const required = new Set<string>(['_rels/.rels', '[content_types].xml']);
	const target = (owner: string, rel: Relationship): string => {
		const path =
			rel.mode === 'Internal' && rel.target && !/[?#]/u.test(rel.target)
				? index.find(resolvePartPath(owner, rel.target))
				: undefined;
		if (!path) throw new Error('A custom ribbon or its image is missing.');
		return path;
	};
	const readLinks = async (owner: string, ribbon: boolean) => {
		const name = index.find(relationshipsPartFor(owner));
		if (!name) return;
		required.add(partNameKey(name));
		const data = await reader.text(name);
		if (!data) throw new Error('Missing Office relationships.');
		for (const link of parseRelationshipsPart(data)) {
			const type = normalizeNamespaceUri(link.type);
			links.push(JSON.stringify([owner, link.id, type, link.target, link.mode]));
			if (ribbon) ribbonBindings.add(JSON.stringify([owner, link.id, type, link.mode]));
			if (ribbon && type === RELATIONSHIP_TYPES.image && link.mode === 'Internal') {
				const image = target(owner, link);
				ribbonParts.add(image);
				parts.add(image);
			}
		}
	};
	const schemas = new Set<string>();
	for (const link of ribbons) {
		if (schemas.has(link.type)) throw new Error('Ambiguous custom ribbon relationships.');
		schemas.add(link.type);
		const path = target('', link);
		ribbonBindings.add(JSON.stringify(['', link.type, path]));
		links.push(JSON.stringify(['', link.type, path]));
		ribbonParts.add(path);
		parts.add(path);
		await readLinks(path, true);
	}
	if (info.partName) await readLinks(info.partName, false);
	for (const path of new Set(info.macroSheetParts)) await readLinks(path, false);
	for (const path of parts) {
		required.add(partNameKey(path));
		links.push(JSON.stringify([path, contentTypeKey(contentTypeForPart(types, path) ?? '')]));
	}
	const seen = new Set<string>();
	for (const name of reader.names) {
		const key = partNameKey(name);
		if (!required.has(key)) continue;
		if (seen.has(key)) throw new Error('Ambiguous macro or custom ribbon part name.');
		seen.add(key);
	}
	return { parts, ribbonParts, ribbonBindings, metadata: JSON.stringify(links.sort()) };
}
