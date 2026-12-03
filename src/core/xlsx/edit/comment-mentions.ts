import { diffText } from '../../text/text-diff';
import { NS, children, first, parseXml } from '../../xml/index';
import type { CommentMention, CommentMessage } from '../model';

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
		if (
			m.start < cursor ||
			m.length < 2 ||
			m.start + m.length > text.length ||
			text[m.start] !== '@' ||
			typeof m.name !== 'string' ||
			!m.name.trim() ||
			m.name.length > NAME_LIMIT
		)
			continue;
		out.push({
			start: m.start,
			length: m.length,
			name: m.name,
			...(m.userId ? { userId: String(m.userId).slice(0, NAME_LIMIT) } : {}),
			...(m.providerId ? { providerId: String(m.providerId).slice(0, NAME_LIMIT) } : {}),
		});
		cursor = m.start + m.length;
	}
	return out;
}

/** The mentions after the text changed from `before` to `after`: those an edit touches are dropped. */
export function shiftMentions(
	before: string,
	after: string,
	mentions: readonly CommentMention[] | undefined,
): CommentMention[] {
	if (!mentions?.length) return [];
	if (before === after) return [...mentions];
	const changes = diffText(before, after);
	const out: CommentMention[] = [];
	for (const m of mentions) {
		const end = m.start + m.length;
		let shift = 0;
		let intact = true;
		for (const change of changes) {
			if (change.fromEnd <= m.start)
				shift += change.toEnd - change.toStart - (change.fromEnd - change.fromStart);
			else if (change.fromStart < end) intact = false;
		}
		if (intact) out.push({ ...m, start: m.start + shift });
	}
	return sanitizeMentions(after, out);
}

/** A mention of a message, wherever it is stored. */
export interface CommentMentionSpan {
	start: number;
	length: number;
	name: string;
	/** `file`: recorded in the source markup; `added`: a `CommentMention` of this session. */
	origin: 'file' | 'added';
}

/** Every mention of a message in position order: the ones its source markup records and the added ones. */
export function commentMentionSpans(message: CommentMessage): CommentMentionSpan[] {
	const spans: CommentMentionSpan[] = [];
	if (message.threadedXml) {
		try {
			const node = parseXml(message.threadedXml).documentElement;
			const container = first(node, 'mentions', NS.tc);
			for (const mention of container ? children(container, 'mention', NS.tc) : []) {
				const start = Number(mention.getAttribute('startIndex'));
				const length = Number(mention.getAttribute('length'));
				if (
					Number.isInteger(start) &&
					Number.isInteger(length) &&
					start >= 0 &&
					length > 0 &&
					start + length <= message.text.length
				)
					spans.push({
						start,
						length,
						name: message.text.slice(start, start + length).replace(/^@/u, ''),
						origin: 'file',
					});
			}
		} catch {
			// Unreadable source markup has no mentions to show.
		}
	}
	for (const m of message.mentions ?? [])
		spans.push({ start: m.start, length: m.length, name: m.name, origin: 'added' });
	return spans.sort((a, b) => a.start - b.start);
}
