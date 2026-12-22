// @vitest-environment jsdom
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { defineCommentsPane, type OfficeUiCommentsPane } from './comments-pane';
import { CommentFormatEdit } from './format-edit';
import type { OfficeComment } from './types';

beforeAll(() => defineCommentsPane());
afterEach(() => document.body.replaceChildren());

describe('the formatted text of an edit box', () => {
	it('gives typed text the format before it, and what replaces text the format of that', () => {
		const edit = new CommentFormatEdit('ab cd', [{ text: 'ab', bold: true }, { text: ' cd' }]);
		edit.retype('abb cd', 3);
		expect(edit.runs).toEqual([{ text: 'abb', bold: true }, { text: ' cd' }]);
		edit.retype('xy cd', 2);
		expect(edit.runs).toEqual([{ text: 'xy', bold: true }, { text: ' cd' }]);
		edit.retype('', 0);
		expect(edit.runs).toEqual([]);
		edit.retype('new', 3);
		expect(edit.runs).toEqual([{ text: 'new' }]);
	});

	it('keeps the formats between two places that changed before it was there', () => {
		const runs = [{ text: 'AAA ' }, { text: 'bold', bold: true }, { text: ' BBB' }];
		const edit = new CommentFormatEdit('AAA bold BBB', runs);
		edit.catchUp('xAAA bold BBBy');
		expect(edit.runs).toEqual([{ text: 'xAAA ' }, { text: 'bold', bold: true }, { text: ' BBBy' }]);
	});

	it('leaves text typed at an edge of a link outside it', () => {
		const link = 'https://example.com';
		const edit = new CommentFormatEdit('link', [{ text: 'link', link }]);
		edit.retype('alink', 1);
		edit.retype('alinkb', 6);
		edit.retype('aliXnkb', 4);
		expect(edit.runs).toEqual([{ text: 'a' }, { text: 'liXnk', link }, { text: 'b' }]);
	});

	it('turns a format on for a selection and off again, and leaves links alone', () => {
		const link = 'https://example.com';
		const edit = new CommentFormatEdit('a link', [{ text: 'a ' }, { text: 'link', link }]);
		edit.toggle('bold', 0, 4);
		expect(edit.runs).toEqual([
			{ text: 'a ', bold: true },
			{ text: 'li', link, bold: true },
			{ text: 'nk', link },
		]);
		expect(edit.has('bold', 0, 4)).toBe(true);
		expect(edit.has('bold', 0, 5)).toBe(false);
		edit.toggle('bold', 0, 4);
		expect(edit.changed).toBe(false);
	});

	it('keeps a format chosen at a caret for the text typed there', () => {
		const edit = new CommentFormatEdit('ab');
		edit.toggle('italic', 1, 1);
		expect(edit.has('italic', 1, 1)).toBe(true);
		edit.retype('aXb', 2);
		expect(edit.runs).toEqual([{ text: 'a' }, { text: 'X', italic: true }, { text: 'b' }]);
	});
});

const LABELS = {
	formats: {
		group: 'Formats',
		bold: 'Bold',
		italic: 'Italic',
		underline: 'Underline',
		strike: 'Strikethrough',
		preview: 'Preview',
	},
};
async function editing(comment: Partial<OfficeComment> = {}, labels = {}) {
	const pane = document.createElement('office-ui-comments-pane') as OfficeUiCommentsPane;
	pane.currentAuthor = 'Ada';
	pane.labels = labels;
	const own = { id: 'c', author: 'Ada', text: 'one two', ...comment };
	pane.threads = [{ id: 't', resolved: false, comments: [own] }];
	document.body.append(pane);
	await pane.updateComplete;
	const root = pane.shadowRoot!;
	const saved = vi.fn();
	pane.addEventListener('comment-edit', (event) => saved((event as CustomEvent).detail));
	root.querySelector<HTMLButtonElement>('[data-action="edit"]')!.click();
	await pane.updateComplete;
	const box = root.querySelector<HTMLTextAreaElement>('textarea.edit-box')!;
	return { pane, root, box, saved };
}

describe('the edit box of the comments pane', () => {
	it('formats the selection by button and key, and says so', async () => {
		const { pane, root, box, saved } = await editing({}, LABELS);
		await vi.waitFor(() => expect(root.querySelector('[data-format]')).toBeTruthy());
		box.setSelectionRange(0, 3);
		root.querySelector<HTMLButtonElement>('[data-format="bold"]')!.click();
		await pane.updateComplete;
		expect(root.querySelector('[data-format="bold"]')!.getAttribute('aria-pressed')).toBe('true');
		expect(root.querySelector('.preview strong')!.textContent).toBe('one');
		box.setSelectionRange(4, 7);
		const press = new KeyboardEvent('keydown', { key: 'i', ctrlKey: true, cancelable: true });
		box.dispatchEvent(press);
		expect(press.defaultPrevented).toBe(true);
		root.querySelector<HTMLButtonElement>('[data-action="save"]')!.click();
		expect(saved).toHaveBeenCalledWith({
			threadId: 't',
			commentId: 'c',
			text: 'one two',
			runs: [{ text: 'one', bold: true }, { text: ' ' }, { text: 'two', italic: true }],
		});
	});

	it('offers none where the product does not', async () => {
		const { root, box, saved } = await editing();
		await Promise.resolve();
		expect(root.querySelector('[data-format]')).toBeNull();
		box.value = 'one';
		root.querySelector<HTMLButtonElement>('[data-action="save"]')!.click();
		expect(saved).toHaveBeenCalledWith({ threadId: 't', commentId: 'c', text: 'one' });
	});

	it('shows a link as one, and not in the draft', async () => {
		const link = 'https://example.com';
		const displayRuns = [{ text: 'one ' }, { text: 'two', link }];
		const { pane, root } = await editing({ displayRuns }, LABELS);
		await vi.waitFor(() => expect(root.querySelector('.preview')).toBeTruthy());
		expect(root.querySelector('a')).toBeNull();
		root.querySelector<HTMLButtonElement>('[data-action="cancel"]')!.click();
		await pane.updateComplete;
		const shown = root.querySelector('a')!;
		expect([shown.href, shown.rel]).toEqual(['https://example.com/', 'noopener noreferrer']);
	});
});
