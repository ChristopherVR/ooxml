import { documentRevisionBlockLists } from '../document-paragraphs';
import type { DocumentModel } from '../model';
import { storyImages } from './drawing-source';
import type { OriginalParts } from './part-import';

/**
 * Adds to a saved result the parts of the original that its carried drawings and comment
 * bodies name (pictures, charts, diagrams, embedded objects), with what they relate to.
 */
export function addOriginalParts(
	bytes: Uint8Array,
	result: DocumentModel,
	parts: OriginalParts,
): Promise<Uint8Array> {
	const images = documentRevisionBlockLists(result).flatMap((blocks) => storyImages(blocks));
	for (const relationships of [
		...images.map((image) => image.sourceRelationships),
		...(result.comments ?? []).map((comment) => comment.contentRelationships),
	])
		for (const relationship of Object.values(relationships ?? {}))
			if (relationship.partName) parts.use(relationship.partName);
	return parts.addTo(bytes);
}
