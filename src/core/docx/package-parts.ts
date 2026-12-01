import type JSZip from 'jszip';
import {
	parseRelationships,
	findOfficeDocumentPart,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
} from '../opc/index';
// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// OPC plumbing (relationships, content types) lives in the sibling `opc` area; this
// module re-exports it and keeps the Word-specific base-part resolution.
export {
	buildRelationshipsXml,
	contentTypeForPart,
	ensureContentTypeDefault,
	parseContentTypes,
	parseRelationships,
	type ContentTypes,
	type Relationship,
} from '../opc/index';

export const DEFAULT_DOCUMENT_PART = 'word/document.xml';
const documentParts = new WeakMap<JSZip, string>();

/** The part name already resolved for this load or save. */
export const mainDocumentPart = (zip: JSZip): string =>
	documentParts.get(zip) ?? DEFAULT_DOCUMENT_PART;

export function bindMainDocumentPart(zip: JSZip, part: string): void {
	documentParts.set(zip, part);
}

export const documentRelationshipsPart = (zip: JSZip): string =>
	relationshipsPartFor(mainDocumentPart(zip));

export async function locateMainDocumentPart(zip: JSZip): Promise<string> {
	const target = await findOfficeDocumentPart(zip);
	// Some callers supply a bare document part in a ZIP without OPC metadata.
	return target === undefined ? DEFAULT_DOCUMENT_PART : resolvePartPath('', target);
}

/** Resolve a story's local targets before handing them to parsers expecting a word/ base. */
export function storyRelationships(
	xml: string | undefined,
	source: string,
): Map<string, Relationship> {
	const rels = parseRelationships(xml);
	if (source.slice(0, source.lastIndexOf('/')) === 'word') return rels;
	for (const [id, rel] of rels)
		if (rel.mode === 'Internal')
			rels.set(id, { ...rel, target: `/${resolvePartPath(source, rel.target)}` });
	return rels;
}

export const readDocumentRelationships = async (zip: JSZip): Promise<Map<string, Relationship>> =>
	storyRelationships(
		await zip.file(documentRelationshipsPart(zip))?.async('string'),
		mainDocumentPart(zip),
	);

export const relatedDocumentPart = async (zip: JSZip, kind: string, fallback: string) =>
	documentPartPath(await readDocumentRelationships(zip), kind, fallback);

/** Resolves the canonical word-relative targets used by the Word part writers and parsers. */
export function resolveInternalTarget(target: string): string {
	return resolvePartPath(DEFAULT_DOCUMENT_PART, target);
}

export function documentPartPath(
	rels: ReadonlyMap<string, Relationship>,
	kind: string,
	fallback: string,
): string {
	const rel = [...rels.values()].find(
		(entry) => entry.mode === 'Internal' && entry.type.endsWith('/' + kind),
	);
	return (rel && resolveInternalTarget(rel.target)) || fallback;
}
