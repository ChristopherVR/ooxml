import type JSZip from 'jszip';
import { allocatePartName, relativePartTarget } from '../../../../opc/clone-part-graph';
import { sameBytes } from '../../../../opc/diff-packages';
import { preservedOfficeExtension } from '../../../../opc/vba-edit-apply';
import { MEDIA_TYPES_ITEM, partNameKey } from '../../../../opc/part-names';
import { assertExclusiveTargets } from '../../../../opc/part-references';
import { relationshipsPartFor, resolvePartPath } from '../../../../opc/relationships';
import { zipPackageReader } from '../../../../opc/vba-reader';
import { officeMainTypeForExtension } from '../../../../opc/vba-content-types';
import { buildXml, elements, makeNS, NS, parseXml } from '../../../../xml/index';
import { replaceOleEmbedding } from '../../utils/ole-embedded-replace';
import { unwrapOleEmbedding } from '../../utils/ole-embedded-extract';
import { oleOfficeExtension } from '../../utils/ole-payload-kind';
import { inferOleExtensionFromTarget, mimeTypeForOleFile } from '../../utils/ole-utils';
import { isOleRelationshipType } from './save-shape-xml-ole';

export interface PendingOleContentUpdate {
	targetPath: string;
	newPayloadBytes: Uint8Array;
	source: string;
	/** Only a new frame creates a part. Only Replace File supplies a name. */
	createAs?: string;
	fileName?: string | undefined;
}

/** Change the part and its metadata in the output archive only. The caller adopts
 * those entries together once serialization and any encryption have succeeded. */
export async function writeOleParts(
	archive: JSZip,
	updates: ReadonlyMap<string, PendingOleContentUpdate>,
): Promise<{ changed: Set<string>; targets: Map<string, string> }> {
	const changed = new Set<string>();
	const targets = new Map<string, string>();
	const reader = zipPackageReader(archive);
	const owned = new Map<string, string>();
	const reserved = new Set(reader.names.map(partNameKey));
	for (const { targetPath, source, createAs } of updates.values()) {
		const key = partNameKey(targetPath);
		if (createAs) {
			if (reserved.has(key)) throw new Error(`Embedded file '${targetPath}' already exists.`);
			reserved.add(key);
		} else {
			owned.set(key, partNameKey(source));
		}
	}
	await assertExclusiveTargets(
		reader,
		new Set(owned.keys()),
		(type, key, source) => isOleRelationshipType(type) && owned.get(key) === source,
	);

	const manifest = parseXml((await reader.text(MEDIA_TYPES_ITEM)) ?? '');
	const root = manifest.documentElement;
	const overrides = new Map<string, ReturnType<typeof makeNS>>();
	for (const node of elements(root)) {
		if (node.localName !== 'Override') continue;
		const key = partNameKey(node.getAttribute('PartName') ?? '');
		overrides.set(key, node);
		reserved.add(key);
	}
	function format(path: string, type: string, previous = path): void {
		const prior = overrides.get(partNameKey(previous));
		const node = prior ?? makeNS(manifest, NS.contentTypes, 'Override');
		node.setAttribute('PartName', '/' + path);
		node.setAttribute('ContentType', type);
		if (!prior) root.appendChild(node);
		changed.add(MEDIA_TYPES_ITEM);
	}

	for (const { targetPath, newPayloadBytes, source, createAs, fileName } of updates.values()) {
		if (createAs) {
			const declared = await oleOfficeExtension(newPayloadBytes);
			if (
				declared &&
				(declared !== inferOleExtensionFromTarget(targetPath) ||
					mimeTypeForOleFile(declared).toLowerCase() !== createAs.toLowerCase())
			)
				throw new Error(`The embedded Office file must be saved as .${declared}.`);
			format(targetPath, createAs);
			archive.file(targetPath, newPayloadBytes, { createFolders: false });
			changed.add(targetPath);
			continue;
		}
		const original = await archive.file(targetPath)?.async('uint8array');
		if (!original) throw new Error(`Missing embedded file '${targetPath}'.`);
		if (!fileName) {
			const before = unwrapOleEmbedding(original).data;
			if (sameBytes(before, newPayloadBytes)) continue;
			const extension = await oleOfficeExtension(before);
			if (extension === 'xlsb')
				throw new Error('Use Replace File to change an embedded binary workbook.');
			if (extension) await preservedOfficeExtension(before, newPayloadBytes);
		}
		const bytes = replaceOleEmbedding(original, newPayloadBytes, { fileName, strict: true });
		if (bytes === original) continue;
		let path = targetPath;
		// A compound wrapper retains its own type. Only a direct payload changes
		// the package part's extension when a different file replaces it.
		const ext = fileName && inferOleExtensionFromTarget(fileName);
		if (ext && bytes === newPayloadBytes && ext !== inferOleExtensionFromTarget(path)) {
			if (!/^[a-z0-9]+$/u.test(ext) || archive.file(relationshipsPartFor(path)))
				throw new Error(`Cannot change the embedded file type of '${path}'.`);
			path = allocatePartName(reserved, `ppt/embeddings/oleObject1.${ext}`, partNameKey);
			const target = relativePartTarget(source, path);
			const rels = relationshipsPartFor(source);
			const doc = parseXml((await reader.text(rels)) ?? '');
			let found = false;
			for (const node of elements(doc.documentElement)) {
				const type = node.getAttribute('Type') ?? '';
				if (
					node.localName !== 'Relationship' ||
					!isOleRelationshipType(type) ||
					node.getAttribute('TargetMode') === 'External' ||
					resolvePartPath(source, node.getAttribute('Target') ?? '') !== targetPath
				)
					continue;
				const role = officeMainTypeForExtension(ext) || ext === 'xlsb' ? 'package' : 'oleObject';
				node.setAttribute('Type', type.slice(0, type.lastIndexOf('/') + 1) + role);
				node.setAttribute('Target', target);
				found = true;
			}
			if (!found) throw new Error(`Cannot locate the relationship for '${targetPath}'.`);
			archive.file(rels, buildXml(doc), { createFolders: false });
			changed.add(rels);
			targets.set(targetPath, target);
			format(path, mimeTypeForOleFile(ext), targetPath);
			archive.remove(targetPath);
			changed.add(targetPath);
		}
		archive.file(path, bytes, { createFolders: false });
		changed.add(path);
	}
	if (changed.has(MEDIA_TYPES_ITEM))
		archive.file(MEDIA_TYPES_ITEM, buildXml(manifest), { createFolders: false });
	return { changed, targets };
}
