import { sha256 } from 'ooxml-core/digest';

import type { ReadableComment } from './read-state';

const shortHash = (text: string): string =>
	Array.from(sha256(new TextEncoder().encode(text)).subarray(0, 16), (byte) =>
		byte.toString(16).padStart(2, '0'),
	).join('');

/**
 * The key a comment is remembered by: a short hash of its author's name and of when it was written.
 * Both survive saving, renaming and copying a file and moving between comment formats; the ids in
 * a file do not. Undefined without a time: such a comment could not be told from another.
 */
export function commentReadKey(comment: ReadableComment): string | undefined {
	const createdAt = comment.createdAt?.trim();
	if (!createdAt) return undefined;
	return shortHash(`ooxml-comment\0${comment.author?.trim() ?? ''}\0${createdAt}`);
}

/**
 * The two further records of a comment read here, so that one edited afterwards is unread again:
 * `version` for the words that were read, and `tracked` to say that words were recorded at all. A
 * comment read before there were versions has neither, and stays read whatever it says now.
 */
export function commentVersionKeys(key: string, text: string | undefined) {
	const words = (text ?? '').replace(/\r\n?/gu, '\n').trim();
	return {
		tracked: shortHash(`ooxml-comment-tracked\0${key}`),
		version: shortHash(`ooxml-comment-version\0${key}\0${words}`),
	};
}
