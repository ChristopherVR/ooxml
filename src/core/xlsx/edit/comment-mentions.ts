import { diffText } from '../../text/text-diff';
import { NS, children, first, parseXml } from '../../xml/index';
import type { CommentMention, CommentMessage } from '../model';
import { sanitizeMentions } from './mention-check';

export { MAX_COMMENT_MENTIONS, sanitizeMentions } from './mention-check';

/**
 * The spans after the text changed from `before` to `after`: those an edit touches are dropped and
 * the others move with the edits before them. The one rule the writer, the editor box and the
 * comments pane share (a diff of the two texts).
 */
export function moveSpans<T extends { start: number; length: number }>(
	before: string,
	after: string,
	spans: readonly T[],
): T[] {
	if (before === after) return [...spans];
	const changes = diffText(before, after);
	const out: T[] = [];
	for (const m of spans) {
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
	return out;
}

/** The mentions after the text changed from `before` to `after` (see `moveSpans`). */
export function shiftMentions(
	before: string,
	after: string,
	mentions: readonly CommentMention[] | undefined,
): CommentMention[] {
	if (!mentions?.length) return [];
	return sanitizeMentions(after, moveSpans(before, after, mentions));
}

/** A mention of a message, wherever it is stored. */
export interface CommentMentionSpan {
	start: number;
	length: number;
	name: string;
	/** `file`: recorded in the source markup; `added`: a `CommentMention` of this session. */
	origin: 'file' | 'added';
}

const fileSpans = new WeakMap<
	CommentMessage,
	{ xml: string; text: string; spans: CommentMentionSpan[] }
>();

/** The source markup's mentions, moved with the edits made to the text since (touched ones dropped). */
function sourceMentionSpans(message: CommentMessage): CommentMentionSpan[] {
	const xml = message.threadedXml;
	if (!xml) return [];
	const cached = fileSpans.get(message);
	if (cached && cached.xml === xml && cached.text === message.text) return cached.spans;
	const spans: CommentMentionSpan[] = [];
	try {
		const node = parseXml(xml).documentElement;
		const container = first(node, 'mentions', NS.tc);
		const before = first(node, 'text', NS.tc)?.textContent ?? '';
		const changes = before === message.text ? [] : diffText(before, message.text);
		for (const mention of container ? children(container, 'mention', NS.tc) : []) {
			const start = Number(mention.getAttribute('startIndex'));
			const length = Number(mention.getAttribute('length'));
			if (
				!Number.isInteger(start) ||
				!Number.isInteger(length) ||
				start < 0 ||
				length < 1 ||
				start + length > before.length
			)
				continue;
			const end = start + length;
			let shift = 0;
			let intact = true;
			for (const change of changes) {
				if (change.fromEnd <= start)
					shift += change.toEnd - change.toStart - (change.fromEnd - change.fromStart);
				else if (change.fromStart < end) intact = false;
			}
			const at = start + shift;
			if (!intact || message.text[at] !== '@') continue;
			spans.push({
				start: at,
				length,
				name: message.text.slice(at + 1, at + length),
				origin: 'file',
			});
		}
	} catch {
		// Unreadable source markup has no mentions to show.
	}
	fileSpans.set(message, { xml, text: message.text, spans });
	return spans;
}

/**
 * Every mention of a message in position order: the ones its source markup records (moved with
 * later edits, the way the writer moves them) and the ones added in the editor.
 */
export function commentMentionSpans(message: CommentMessage): CommentMentionSpan[] {
	const spans = [...sourceMentionSpans(message)];
	for (const m of message.mentions ?? [])
		spans.push({ start: m.start, length: m.length, name: m.name, origin: 'added' });
	return spans.sort((a, b) => a.start - b.start);
}
