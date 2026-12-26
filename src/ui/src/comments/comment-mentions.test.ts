// @vitest-environment jsdom
// `@` in the boxes of the comments pane: the people of the host's directory, and nothing without one.
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import type { PeopleDirectoryProvider, PersonRecord } from 'ooxml-core/embedding';
import { defineCommentsPane, type OfficeUiCommentsPane } from './comments-pane';
import { CommentFormatEdit } from './format-edit';
import type { OfficeCommentThread } from './types';

const ADA: PersonRecord = { id: '1', displayName: 'Ada Lovelace', email: 'ada@example.com' };
const BOB: PersonRecord = { id: '2', displayName: 'Bob' };
const THREADS: OfficeCommentThread[] = [
	{ id: 't1', resolved: false, comments: [{ id: 'c1', author: 'Me', text: 'First' }] },
];
const FORMATS = {
	group: 'Formatting',
	bold: 'Bold',
	italic: 'Italic',
	underline: 'Underline',
	strike: 'Strike',
	preview: 'Preview',
};
const search = vi.fn<PeopleDirectoryProvider['search']>();

beforeAll(() => defineCommentsPane());
beforeEach(() => search.mockReset().mockReturnValue([ADA, BOB]));
afterEach(() => document.body.replaceChildren());

async function pane(people: PeopleDirectoryProvider | null): Promise<OfficeUiCommentsPane> {
	const el = document.createElement('office-ui-comments-pane') as OfficeUiCommentsPane;
	el.threads = THREADS;
	el.currentAuthor = 'Me';
	el.people = people;
	el.mentionLink = ({ email }) => email && `mailto:${email}`;
	el.labels = {
		formats: FORMATS,
		mentions: { list: 'People', found: (count) => `${count} found`, none: 'Nobody' },
	};
	document.body.append(el);
	await el.updateComplete;
	return el;
}
const boxOf = (el: OfficeUiCommentsPane, name: string) =>
	el.shadowRoot!.querySelector<HTMLTextAreaElement>(`textarea.${name}`)!;
const listOf = (box: HTMLTextAreaElement) =>
	box.nextElementSibling!.querySelector<HTMLElement>('[role="listbox"]');
const names = (box: HTMLTextAreaElement) =>
	[...(listOf(box)?.children ?? [])].map((option) => option.textContent);
async function use(box: HTMLTextAreaElement, attached = true): Promise<void> {
	box.focus();
	if (attached) await vi.waitFor(() => expect(listOf(box)).not.toBeNull());
	await vi.waitFor(() => expect(box.parentElement!.querySelector('.format')).not.toBeNull());
}
function write(box: HTMLTextAreaElement, text: string): void {
	box.value += text;
	box.setSelectionRange(box.value.length, box.value.length);
	box.dispatchEvent(new InputEvent('input', { bubbles: true, composed: true }));
}
const press = (box: HTMLTextAreaElement, key: string, more: KeyboardEventInit = {}) =>
	box.dispatchEvent(
		new KeyboardEvent('keydown', { key, bubbles: true, composed: true, cancelable: true, ...more }),
	);
const heard = (el: HTMLElement, type: string) => {
	const spy = vi.fn();
	el.addEventListener(type, (event) => spy((event as CustomEvent).detail));
	return spy;
};

describe('mentions in the comments pane', () => {
	it('offers the people the directory finds and links the name of the one that is picked', async () => {
		const el = await pane({ search });
		const box = boxOf(el, 'new');
		await use(box);
		write(box, 'Ask @AD');
		await vi.waitFor(() => expect(names(box)).toEqual(['Ada Lovelace ada@example.com', 'Bob']));
		expect(search).toHaveBeenCalledTimes(1);
		expect(search.mock.calls[0]![0]).toMatchObject({ query: 'ad', limit: 8 });
		expect(box.getAttribute('aria-activedescendant')).toBe(listOf(box)!.children[0]!.id);
		press(box, 'Enter');
		expect(box.value).toBe('Ask @Ada Lovelace ');
		expect(listOf(box)!.hidden).toBe(true);
		write(box, 'now');
		const added = heard(el, 'comment-add');
		press(box, 'Enter', { ctrlKey: true });
		expect(added).toHaveBeenCalledWith({
			text: 'Ask @Ada Lovelace now',
			runs: [
				{ text: 'Ask ' },
				{ text: '@Ada Lovelace', link: 'mailto:ada@example.com' },
				{ text: ' now' },
			],
		});
	});

	it('writes the name alone for a person without an address, in a reply and by a click', async () => {
		const el = await pane({ search });
		const box = boxOf(el, 'reply-box');
		await use(box);
		write(box, '@b');
		await vi.waitFor(() => expect(names(box)).toHaveLength(2));
		(listOf(box)!.children[1] as HTMLElement).click();
		const replied = heard(el, 'comment-reply');
		press(box, 'Enter', { ctrlKey: true });
		expect(replied).toHaveBeenCalledWith({ threadId: 't1', text: '@Bob' });
	});

	it('mentions somebody in a comment that is edited', async () => {
		const el = await pane({ search });
		el.shadowRoot!.querySelector<HTMLButtonElement>('[data-action="edit"]')!.click();
		await el.updateComplete;
		const box = boxOf(el, 'edit-box');
		await use(box);
		write(box, ' @a');
		await vi.waitFor(() => expect(names(box)).toHaveLength(2));
		press(box, 'Tab');
		const edited = heard(el, 'comment-edit');
		el.shadowRoot!.querySelector<HTMLButtonElement>('[data-action="save"]')!.click();
		expect(edited.mock.calls[0]![0]).toMatchObject({
			commentId: 'c1',
			runs: [
				{ text: 'First ' },
				{ text: '@Ada Lovelace', link: 'mailto:ada@example.com' },
				{ text: ' ' },
			],
		});
	});

	it('closes the list with Escape and keeps the edit open', async () => {
		const el = await pane({ search });
		el.shadowRoot!.querySelector<HTMLButtonElement>('[data-action="edit"]')!.click();
		await el.updateComplete;
		const box = boxOf(el, 'edit-box');
		await use(box);
		write(box, ' @a');
		await vi.waitFor(() => expect(names(box)).toHaveLength(2));
		press(box, 'Escape');
		expect(listOf(box)!.hidden).toBe(true);
		await el.updateComplete;
		expect(boxOf(el, 'edit-box')).toBe(box);
	});

	it('neither offers nor asks for anybody without a directory', async () => {
		const el = await pane(null);
		const box = boxOf(el, 'new');
		await use(box, false);
		write(box, 'Ask @a');
		await new Promise((resolve) => setTimeout(resolve, 200));
		expect(box.nextElementSibling!.childElementCount).toBe(0);
		expect(box.hasAttribute('aria-haspopup')).toBe(false);
		// One that is taken away is asked no more.
		const other = await pane({ search });
		const used = boxOf(other, 'new');
		await use(used);
		other.people = null;
		write(used, '@a');
		await new Promise((resolve) => setTimeout(resolve, 200));
		expect(search).not.toHaveBeenCalled();
	});

	it('offers nobody when the directory fails or the comment was posted meanwhile', async () => {
		const el = await pane({ search });
		const box = boxOf(el, 'new');
		await use(box);
		search.mockRejectedValueOnce(new Error('offline'));
		write(box, '@a');
		await vi.waitFor(() =>
			expect(box.nextElementSibling!.querySelector('[role="status"]')!.textContent).toBe('Nobody'),
		);
		expect(listOf(box)!.hidden).toBe(true);
		let answer!: (people: PersonRecord[]) => void;
		search.mockReturnValueOnce(new Promise((resolve) => (answer = resolve)));
		write(box, 'd');
		await vi.waitFor(() => expect(search).toHaveBeenCalledTimes(2));
		press(box, 'Enter', { ctrlKey: true });
		answer([ADA]);
		await new Promise((resolve) => setTimeout(resolve, 0));
		expect(listOf(box)!.hidden).toBe(true);
	});
});

describe('a name put in a draft', () => {
	it('is one step to undo, and what follows it is no link', () => {
		const draft = new CommentFormatEdit('');
		draft.retype('Hi @ad', 6);
		draft.putName(3, 6, '@Ada', 'mailto:ada@example.com');
		draft.retype('Hi @Ada there', 13);
		expect(draft.runs).toEqual([
			{ text: 'Hi ' },
			{ text: '@Ada', link: 'mailto:ada@example.com' },
			{ text: ' there' },
		]);
		draft.travel(true);
		expect(draft.travel(true)).toEqual({ text: 'Hi @ad', from: 6, to: 6 });
		expect(draft.runs).toEqual([{ text: 'Hi @ad' }]);
	});
});
