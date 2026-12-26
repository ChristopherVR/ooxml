import { sha256 } from 'ooxml-core/digest';

import type { ReadableComment } from './read-state';

/**
 * The key a comment is remembered by: a short hash of its author's name and of when it was written.
 * Both survive saving, renaming and copying a file and moving between comment formats; the ids in
 * a file do not. Undefined without a time: such a comment could not be told from another.
 */
export function commentReadKey(comment: ReadableComment): string | undefined {
	const createdAt = comment.createdAt?.trim();
	if (!createdAt) return undefined;
	const text = `ooxml-comment\0${comment.author?.trim() ?? ''}\0${createdAt}`;
	const hash = sha256(new TextEncoder().encode(text));
	return Array.from(hash.subarray(0, 16), (byte) => byte.toString(16).padStart(2, '0')).join('');
}
