// Puts the parts of carried drawings (`carried-drawings.ts`) into a package.
import type JSZip from 'jszip';
import { relativePartTarget } from '../opc/clone-part-graph';
import { ensureContentTypeDefault } from '../opc/content-types';
import { ensureContentTypeOverride } from '../opc/package';
import {
	buildRelationshipsXml,
	relationshipsPartFor,
	type Relationship,
} from '../opc/relationships';
import type { CarriedPart } from './kept-drawing';

const CONTENT_TYPES = '[Content_Types].xml';
const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

/** Writes `parts` with their relationships and content types; one without a name is the package. */
export async function placeCarriedParts(zip: JSZip, parts: readonly CarriedPart[]): Promise<void> {
	for (const { name, content, contentType, relationships } of parts) {
		const isXml = typeof content === 'string';
		if (name) {
			zip.file(name, isXml ? DECLARATION + content : content, { createFolders: false });
			if (isXml) await ensureContentTypeOverride(zip, name, contentType);
			else {
				const types = await zip.file(CONTENT_TYPES)?.async('string');
				const extension = name.slice(name.lastIndexOf('.') + 1);
				const changed = ensureContentTypeDefault(types, extension, contentType);
				if (changed) zip.file(CONTENT_TYPES, changed);
			}
		}
		const entries = Object.entries(relationships);
		if (!entries.length) continue;
		const declared = new Map(
			entries.map(([id, { type, partName }]): [string, Relationship] => [
				id,
				{ id, type, target: relativePartTarget(name, partName), mode: 'Internal' },
			]),
		);
		zip.file(relationshipsPartFor(name), buildRelationshipsXml(declared), {
			createFolders: false,
		});
	}
}
