// @mention typeahead for a comment or reply box (a textarea). The people come from the host's
// directory provider (`customization.people`); without one nothing is attached and `@` is plain
// text. The box follows its text so a mention survives edits around it and is dropped when its
// label is edited, the same rule the file writer applies to imported mentions.
import type { PeopleDirectoryProvider, PersonRecord } from 'ooxml-core/embedding';
import {
	commentMentionSpans,
	moveSpans,
	type CommentMention,
	type CommentMessage,
} from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { attachMentionTypeahead } from '../../comments/mention-typeahead';
import { insertMention, type OfficeCommentMention } from '../../comments/mentions';

export { MENTION_SEARCH_DELAY } from '../../comments/mention-typeahead';

type Origin = 'file' | 'added' | 'new';
type Tracked = OfficeCommentMention & { origin: Origin };

export interface MentionBox {
	/** The suggestion list and its status line: put them right after the box's field. */
	elements: HTMLElement[];
	/** The mentions added in this box and the earlier session, positioned in its text; undefined without a directory. */
	added(): CommentMention[] | undefined;
}

/**
 * Attaches the typeahead to `area` when the host gave a people directory. `message` seeds the
 * mentions the comment already has.
 */
export function attachMentions(
	ctx: EditorContext,
	area: HTMLTextAreaElement,
	message: CommentMessage | undefined,
	directory: PeopleDirectoryProvider | undefined,
): MentionBox {
	if (!directory) return { elements: [], added: () => undefined };
	const accounts = new Map<string, { userId?: string; providerId?: string }>();
	let tracked: Tracked[] = [];
	if (message) {
		const added = message.mentions ?? [];
		tracked = commentMentionSpans(message).map((span, index) => {
			const id = `${span.origin}:${index}`;
			if (span.origin === 'added') {
				const source = added.find((m) => m.start === span.start && m.length === span.length);
				accounts.set(id, {
					...(source?.userId ? { userId: source.userId } : {}),
					...(source?.providerId ? { providerId: source.providerId } : {}),
				});
			}
			return {
				start: span.start,
				length: span.length,
				id,
				name: span.name,
				origin: span.origin,
			};
		});
	}
	let before = area.value;

	const pick = (person: PersonRecord) => {
		const caret = area.selectionStart ?? area.value.length;
		const id = `new:${person.id}`;
		accounts.set(id, {
			...(person.userId ? { userId: person.userId } : {}),
			...(person.providerId ? { providerId: person.providerId } : {}),
		});
		const result = insertMention(area.value, tracked, caret, { id, name: person.displayName });
		tracked = result.mentions.map((m) =>
			'origin' in m ? (m as Tracked) : { ...m, origin: 'new' as const },
		);
		area.value = result.text;
		before = result.text;
		area.setSelectionRange(result.caret, result.caret);
	};
	area.addEventListener('input', () => {
		tracked = moveSpans(before, area.value, tracked);
		before = area.value;
	});
	const { elements } = attachMentionTypeahead(area, {
		people: () => directory,
		labels: () => ({
			list: ctx.t('People to mention'),
			found: (count) =>
				ctx.t('People found: {count}. Use the up and down arrow keys to choose one.', { count }),
			none: ctx.t('No people found.'),
		}),
		classes: {
			list: 'xve-mention-list',
			option: 'xve-mention-option',
			email: 'xve-mention-email',
			status: 'xve-visually-hidden',
		},
		pick,
	});

	return {
		elements: [...elements],
		added: () =>
			tracked
				.filter((m) => m.origin !== 'file')
				.map((m) => ({
					start: m.start,
					length: m.length,
					name: m.name ?? '',
					...(accounts.get(m.id ?? '') ?? {}),
				})),
	};
}
