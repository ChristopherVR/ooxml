// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type JSZip from 'jszip';
import { ensureContentTypeOverride, ensureDocumentRelationship } from './zip-parts';

const NUMBERING_RELATIONSHIP_TYPE =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering';
const NUMBERING_CONTENT_TYPE =
	'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml';

/** Adds the content-type override and word-part relationship for a newly created `word/numbering.xml`. */
export const DEFAULT_NUMBERING_PART = 'word/numbering.xml';

export async function registerNumberingPart(zip: JSZip, part: string): Promise<void> {
	await ensureContentTypeOverride(zip, part, NUMBERING_CONTENT_TYPE);
	if (part === DEFAULT_NUMBERING_PART)
		await ensureDocumentRelationship(zip, NUMBERING_RELATIONSHIP_TYPE, 'numbering.xml');
}
