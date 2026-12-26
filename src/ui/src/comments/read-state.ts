/**
 * Which comments a person has not read yet: the rules, for every product that has comments. Office
 * keeps this per person and outside the file, so nothing here is ever written into a document.
 */
import { sha256 } from 'ooxml-core/digest';

/** The fields of a comment or a reply these rules need. */
export interface ReadableComment {
	author?: string | undefined;
	/** When it was written, exactly as the file stores it. */
	createdAt?: string | undefined;
}

/** A comment older than this is never unread, and a record not seen for this long is dropped. */
export const COMMENT_READ_DAYS = 180;
/** The most comments remembered as read; the ones seen longest ago go first. */
export const COMMENT_READ_LIMIT = 10_000;

const DAY = 86_400_000;

/** Whole days since 1970, the only time kept with a record. */
export const readStateDay = (now: number = Date.now()): number => Math.floor(now / DAY);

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

/** Whether `comment` is by the person at the screen. `me` is empty when they set no name. */
export function isOwnComment(comment: ReadableComment, me: string | undefined): boolean {
	const name = me?.trim().toLowerCase();
	return !!name && comment.author?.trim().toLowerCase() === name;
}

/** Whether `comment` is unread unless a record says otherwise: someone else's, dated and recent. */
export function canBeUnread(
	comment: ReadableComment,
	me: string | undefined,
	now: number = Date.now(),
): boolean {
	const written = Date.parse(comment.createdAt?.trim() ?? '');
	return written > now - COMMENT_READ_DAYS * DAY && !isOwnComment(comment, me);
}
