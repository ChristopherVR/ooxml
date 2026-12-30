// Drops the media parts and links a save released (Change Picture replaced the image of the last
// picture using them). A part goes only when no relationship in the package still points at it, and a
// relationship goes only when its owner part no longer names its id, so a picture elsewhere, in
// a header, a text box or a note, that shares the part keeps it.
import type JSZip from 'jszip';
import {
	buildContentTypesXml,
	buildRelationshipsXml,
	parseContentTypes,
	parseRelationships,
	partNameKey,
	relationshipSource,
	resolvePartPath,
} from '../opc/index';
import { describeRelationship } from './relationship-allocator';

/** `"rId1"` or `'rId1'` anywhere in the owner part's text counts as a use of the id. */
function names(xml: string, id: string): boolean {
	return xml.includes(`"${id}"`) || xml.includes(`'${id}'`);
}

/** The relationships of a part, or `undefined` when they cannot be read. */
export function readRelationships(
	xml: string | undefined,
): ReturnType<typeof parseRelationships> | undefined {
	try {
		return parseRelationships(xml);
	} catch {
		return undefined;
	}
}

export async function pruneReleasedMedia(zip: JSZip, released: ReadonlySet<string>): Promise<void> {
	if (!released.size) return;
	const keys = new Map([...released].map((name) => [name.toLowerCase(), name]));
	const stillUsed = new Set<string>();
	for (const relsName of Object.keys(zip.files)) {
		if (!/\.rels$/i.test(relsName) || zip.files[relsName]?.dir) continue;
		const owner = relationshipSource(relsName);
		if (owner === undefined) continue;
		const text = await zip.file(relsName)!.async('string');
		const relationships = readRelationships(text);
		// It may name any of them, and tidying up must not stop a save: everything stays.
		if (!relationships) return;
		let ownerXml: string | undefined;
		let changed = false;
		for (const [id, relationship] of [...relationships]) {
			const external = relationship.mode === 'External';
			const part = external ? '' : resolvePartPath(owner, relationship.target).replace(/^\//, '');
			const target = part.toLowerCase();
			const described = released.has(describeRelationship(relationship));
			if (described || (keys.has(target) && relationship.type.endsWith('/image'))) {
				const file = owner ? zip.file(owner) : undefined;
				ownerXml ??= file ? await file.async('string') : '';
				if (file && !names(ownerXml, id)) {
					relationships.delete(id);
					// The part of a layer goes with the last relationship to it.
					if (described && part) keys.set(target, part);
					changed = true;
					continue;
				}
			}
			stillUsed.add(target);
		}
		if (changed) zip.file(relsName, buildRelationshipsXml(relationships));
	}
	await removeMediaParts(
		zip,
		[...keys].filter(([key]) => !stillUsed.has(key)).map(([, name]) => name),
	);
}

/** Delete the named entries and their content type overrides, leaving extension defaults intact. */
export async function removeMediaParts(zip: JSZip, names: Iterable<string>): Promise<void> {
	const removed = new Set<string>();
	for (const name of names) {
		if (!zip.file(name)) continue;
		zip.remove(name);
		removed.add(partNameKey(name));
	}
	if (!removed.size) return;
	const typesXml = await zip.file('[Content_Types].xml')?.async('string');
	if (!typesXml) return;
	const types = parseContentTypes(typesXml);
	let edited = false;
	for (const name of types.overrides.keys())
		if (removed.has(partNameKey(name))) edited = types.overrides.delete(name) || edited;
	if (edited) zip.file('[Content_Types].xml', buildContentTypesXml(types));
}
