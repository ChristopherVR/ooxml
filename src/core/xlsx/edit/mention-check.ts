// The check of a message's mentions, apart from the text diff that moves them with an edit.
import { stripUnsafeLabel } from '../../text/safe-label';
import type { CommentMention } from '../model';

/** The most mentions one message keeps (a file or a collaborator is untrusted). */
export const MAX_COMMENT_MENTIONS = 128;
const NAME_LIMIT = 256;

/**
 * The mentions that really mark `text`: inside it, starting at an `@`, at most one per stretch of
 * text, sorted. Anything else (a stale offset, an overlap, a missing name) is dropped.
 */
export function sanitizeMentions(
	text: string,
	mentions: readonly CommentMention[] | undefined,
): CommentMention[] {
	const out: CommentMention[] = [];
	let cursor = 0;
	const sorted = [...(mentions ?? [])]
		.filter((m) => Number.isInteger(m.start) && Number.isInteger(m.length))
		.sort((a, b) => a.start - b.start);
	for (const m of sorted) {
		if (out.length >= MAX_COMMENT_MENTIONS) break;
		const name = typeof m.name === 'string' ? stripUnsafeLabel(m.name).trim() : '';
		const userId = typeof m.userId === 'string' ? stripUnsafeLabel(m.userId).trim() : '';
		const providerId =
			typeof m.providerId === 'string' ? stripUnsafeLabel(m.providerId).trim() : '';
		if (
			m.start < cursor ||
			m.length < 2 ||
			m.start + m.length > text.length ||
			text[m.start] !== '@' ||
			!name ||
			name.length > NAME_LIMIT
		)
			continue;
		out.push({
			start: m.start,
			length: m.length,
			name,
			...(userId ? { userId: userId.slice(0, NAME_LIMIT) } : {}),
			...(providerId ? { providerId: providerId.slice(0, NAME_LIMIT) } : {}),
		});
		cursor = m.start + m.length;
	}
	return out;
}
