import type { DocumentModel, PendingMediaPart } from './model';
import { sharedWeakMap } from './shared-state';

// Keep media out of the document's JSON, like the pictures on a loaded
// package. A merge and its writer can be in different bundles.
type Media = ReadonlyMap<string, PendingMediaPart>;
const staged = sharedWeakMap<DocumentModel, Media>('docx.mergeMedia.v1');

export function rememberMergeMedia(source: DocumentModel, target: DocumentModel, added: Media) {
	const previous = staged.get(source);
	if (!previous?.size && !added.size) return;
	const media = new Map(previous);
	for (const [name, part] of added) media.set(name, part);
	staged.set(target, media);
	return new Map(
		[...media].map(
			([name, part]) =>
				[name, { contentType: part.contentType, bytes: part.bytes.slice() }] as const,
		),
	);
}

/** Gives `target`, a changed copy of `source`, the same staged media. */
export function keepMergeMedia(source: DocumentModel, target: DocumentModel): void {
	const media = staged.get(source);
	if (media) staged.set(target, media);
}

export function withMergeMedia(model: DocumentModel, pending?: Media): Media | undefined {
	const media = staged.get(model);
	if (!media?.size) return pending;
	const parts = new Map(media);
	for (const [name, part] of pending ?? []) {
		const current = parts.get(name);
		if (
			current &&
			(current.contentType !== part.contentType ||
				current.bytes.length !== part.bytes.length ||
				current.bytes.some((byte, i) => byte !== part.bytes[i]))
		)
			throw new Error('A pending media part conflicts with a merge picture.');
		parts.set(name, part);
	}
	return parts;
}
