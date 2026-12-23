// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Minimal string-level surgery for OPC package plumbing, used only to create parts (settings.xml,
// comments.xml...) that a source package may lack. The generic helpers are in `ooxml-opc`.
import { ensureRelationship } from '../opc/index';
import type JSZip from 'jszip';
import {
	documentRelationshipsPart,
	mainDocumentPart,
	resolveInternalTarget,
} from './package-parts';

export { ensureContentTypeOverride } from '../opc/index';

/** Returns the relationship id for `target`, creating the relationship (and rels part) if needed. */
export const ensureDocumentRelationship = (zip: JSZip, type: string, target: string) => {
	const main = mainDocumentPart(zip);
	return ensureRelationship(
		zip,
		documentRelationshipsPart(zip),
		type,
		main.slice(0, main.lastIndexOf('/') + 1) === 'word/'
			? target
			: `/${resolveInternalTarget(target)}`,
	);
};
