// Deletes the comment parts of a document that lost its last comment, as Word does: an empty part
// would still say the document was reviewed, and its relationships still name what comments held.
import type JSZip from 'jszip';
import { saveEnvironmentOf } from '../opc/reproducible';
import { COMMENT_PARTS, type CommentParts } from './comment-parts';
import { removePart, removeRelationships } from './package-information-save';
import {
	documentRelationshipsPart,
	resolveInternalTarget,
	storyRelationships,
} from './package-parts';
import { relationshipsPartFor } from './part-relationships';

const RELATIONSHIPS = new Set<string>([
	...Object.values(COMMENT_PARTS).map((part) => part.relationship),
	'http://purl.oclc.org/ooxml/officeDocument/relationships/comments',
]);

/**
 * Removes the parts with their relationships and content types. The pictures of the comments are
 * released: the save deletes those that nothing else in the package uses.
 */
export async function removeCommentParts(zip: JSZip, parts: CommentParts): Promise<void> {
	const { path } = parts.comments;
	const relationships = storyRelationships(
		await zip.file(relationshipsPartFor(path))?.async('string'),
		path,
	);
	const released = (saveEnvironmentOf(zip).releasedMedia ??= new Set());
	for (const { type, mode, target } of relationships.values())
		if (mode === 'Internal' && type.endsWith('/image')) released.add(resolveInternalTarget(target));
	for (const part of Object.values(parts))
		if (part.xml !== undefined) await removePart(zip, part.path);
	await removeRelationships(zip, documentRelationshipsPart(zip), (type) => RELATIONSHIPS.has(type));
}
