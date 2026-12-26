// `@` in the boxes of the comments pane. Loaded with the first box that is used where the host has a
// directory of people.
import type { OfficeUiCommentsPane } from './comments-pane';
import { attachMentionTypeahead } from './mention-typeahead';
import { insertMention } from './mentions';

const offered = new WeakSet<HTMLTextAreaElement>();

/** Offers the pane's people in `box`; `put` is told of each name put in place of a part of its text. */
export function offerPeople(
	pane: OfficeUiCommentsPane,
	box: HTMLTextAreaElement,
	put: (start: number, end: number, name: string, link: string | undefined) => void,
): void {
	if (offered.has(box)) return;
	offered.add(box);
	const { elements, update } = attachMentionTypeahead(box, {
		people: () => (pane.readOnly ? null : pane.people),
		labels: () => pane.labels.mentions!,
		classes: { list: 'people', option: 'person', email: 'email', status: 'unseen' },
		pick: ({ id, displayName, ...person }) => {
			const end = box.selectionStart;
			const { text, caret } = insertMention(box.value, [], end, { id, name: displayName });
			const name = `@${displayName}`;
			box.value = text;
			box.setSelectionRange(caret, caret);
			put(caret - name.length - 1, end, name, pane.mentionLink?.({ id, displayName, ...person }));
		},
	});
	// The place for them, right after the box.
	box.nextElementSibling!.append(...elements);
	// An `@` that was typed before the list was there.
	if (box.matches(':focus')) update();
}
