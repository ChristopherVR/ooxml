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

	it('undoes and redoes words, formats and links, each as one step', () => {
		const edit = new CommentFormatEdit('');
		for (const text of ['o', 'on', 'one', 'one ', 'one t', 'one tw'])
			edit.retype(text, text.length);
		edit.toggle('bold', 0, 3);
		edit.setLink(4, 6, 'https://example.com');
		const done = edit.runs;
		expect(edit.travel(true)).toEqual({ text: 'one tw', from: 4, to: 6 });
		expect(edit.runs).toEqual([{ text: 'one', bold: true }, { text: ' tw' }]);
		expect(edit.travel(true)).toEqual({ text: 'one tw', from: 0, to: 3 });
		expect(edit.runs).toEqual([{ text: 'one tw' }]);
		expect(edit.travel(true)).toEqual({ text: 'one ', from: 4, to: 4 });
		expect(edit.travel(true)).toEqual({ text: '', from: 0, to: 0 });
		expect(edit.travel(true)).toBeUndefined();
		for (let step = 0; step < 4; step++) expect(edit.travel(false)).toBeDefined();
		expect(edit.runs).toEqual(done);
		edit.travel(true);
		edit.retype('one twX', 7);
		expect(edit.travel(false)).toBeUndefined();
	});

	it('undoes letters taken away together, and not with those typed before', () => {
		const edit = new CommentFormatEdit('');
		for (const text of ['a', 'ab', 'abc', 'ab', 'a']) edit.retype(text, text.length);
		expect(edit.travel(true)).toEqual({ text: 'abc', from: 3, to: 3 });
		expect(edit.travel(true)).toEqual({ text: '', from: 0, to: 0 });
	});

	it('undoes what an input method wrote as one step for each word', () => {
		const edit = new CommentFormatEdit('');
		for (const text of ['k', 'か', 'かn', '漢']) edit.retype(text, text.length, true);
		edit.settle();
		for (const text of ['漢j', '漢字']) edit.retype(text, text.length, true);
		expect(edit.travel(true)!.text).toBe('漢');
		expect(edit.travel(true)!.text).toBe('');
	});

	it('gives a new text without the space around it, and only when it is formatted', () => {
		const edit = new CommentFormatEdit('');
		edit.retype('  ab \n', 6);
		expect(edit.trimmed).toBeUndefined();
		edit.toggle('bold', 0, 3);
		expect(edit.trimmed).toEqual([{ text: 'a', bold: true }, { text: 'b' }]);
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

describe('links in an edit box', () => {
	const link = 'https://example.com';
	const other = 'https://example.org';

	it('finds the whole link at a caret or around a selection', () => {
		const edit = new CommentFormatEdit('a link b', [
			{ text: 'a ' },
			{ text: 'li', link },
			{ text: 'nk', link, bold: true },
			{ text: ' b' },
		]);
		const whole = { href: link, from: 2, to: 6 };
		for (const [from, to] of [
			[2, 2],
			[4, 4],
			[6, 6],
			[3, 5],
		] as const)
			expect(edit.linkAt(from, to)).toEqual(whole);
		expect(edit.linkAt(1, 1)).toBeUndefined();
		expect(edit.linkAt(1, 4)).toBeUndefined();
	});

	it('makes, changes and takes away a link, and keeps the formats', () => {
		const edit = new CommentFormatEdit('ab cd', [{ text: 'ab', bold: true }, { text: ' cd' }]);
		edit.setLink(1, 4, link);
		expect(edit.runs).toEqual([
			{ text: 'a', bold: true },
			{ text: 'b', bold: true, link },
			{ text: ' c', link },
			{ text: 'd' },
		]);
		edit.setLink(1, 4, other);
		expect(edit.linkAt(2, 2)?.href).toBe(other);
		edit.setLink(1, 4, undefined);
		expect(edit.changed).toBe(false);
	});

	it('are made from the address that is typed, once it is one', async () => {
		const labels = {
			formats: {
				...LABELS.formats,
				link: {
					button: 'Link',
					address: 'Address',
					apply: 'Apply',
					remove: 'Remove',
					invalid: 'No',
				},
			},
		};
		const { pane, root, box, saved } = await editing({}, labels);
		await vi.waitFor(() => expect(root.querySelector('[data-format]')).toBeTruthy());
		expect(root.querySelector('[data-format="link"]')).toBeNull();
		pane.checkLink = (typed) => (typed.startsWith('https://') ? typed : undefined);
		await pane.updateComplete;
		box.setSelectionRange(0, 3);
		box.dispatchEvent(new Event('select'));
		await pane.updateComplete;
		root.querySelector<HTMLButtonElement>('[data-format="link"]')!.click();
		await pane.updateComplete;
		const field = root.querySelector<HTMLInputElement>('.link input')!;
		expect(root.querySelector('[data-link="remove"]')).toBeNull();
		const type = async (value: string) => {
			field.value = value;
			field.dispatchEvent(new Event('input'));
			field.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', cancelable: true }));
			await pane.updateComplete;
		};
		await type('nowhere');
		expect(field.getAttribute('aria-invalid')).toBe('true');
		expect(root.querySelector('.link [role="alert"]')!.textContent).toBe('No');
		await type(link);
		expect(root.querySelector('.link')).toBeNull();
		root.querySelector<HTMLButtonElement>('[data-action="save"]')!.click();
		expect(saved).toHaveBeenCalledWith({
			threadId: 't',
			commentId: 'c',
			text: 'one two',
			runs: [{ text: 'one', link }, { text: ' two' }],
		});
	});

	it('closes the address with Escape and goes on with the edit', async () => {
		const { pane, root, box } = await editing(
			{ displayRuns: [{ text: 'one', link }, { text: ' two' }] },
			{
				formats: {
					...LABELS.formats,
					link: { button: 'L', address: 'A', apply: 'P', remove: 'R', invalid: 'N' },
				},
			},
		);
		pane.checkLink = (typed) => typed;
		await vi.waitFor(() => expect(root.querySelector('[data-format="link"]')).toBeTruthy());
		box.setSelectionRange(1, 1);
		box.dispatchEvent(new Event('select'));
		await pane.updateComplete;
		root.querySelector<HTMLButtonElement>('[data-format="link"]')!.click();
		await pane.updateComplete;
		expect(root.querySelector<HTMLInputElement>('.link input')!.value).toBe(link);
		expect(root.querySelector('[data-link="remove"]')).toBeTruthy();
		const escape = new KeyboardEvent('keydown', { key: 'Escape', cancelable: true });
		root.querySelector('.link input')!.dispatchEvent(escape);
		await pane.updateComplete;
		expect(root.querySelector('.link')).toBeNull();
		expect(root.querySelector('.edit-box')).toBeTruthy();
	});
});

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

describe('the boxes of a new comment and a reply', () => {
	const write = async (pane: OfficeUiCommentsPane, name: string, text: string) => {
		const box = pane.shadowRoot!.querySelector<HTMLTextAreaElement>(`textarea.${name}`)!;
		box.focus();
		box.value = text;
		box.dispatchEvent(new InputEvent('input'));
		await vi.waitFor(() =>
			expect(box.parentElement!.querySelector('[data-format="bold"]')).toBeTruthy(),
		);
		return box;
	};
	const press = (box: HTMLElement, key: string, init: KeyboardEventInit = {}) => {
		const event = new KeyboardEvent('keydown', { key, ctrlKey: true, cancelable: true, ...init });
		box.dispatchEvent(event);
		return event.defaultPrevented;
	};

	it.each([
		['new', 'comment-add', {}],
		['reply-box', 'comment-reply', { threadId: 't' }],
	])('%s is sent with its formatting', async (name, type, extra) => {
		const { pane, root } = await editing({}, LABELS);
		root.querySelector<HTMLButtonElement>('[data-action="cancel"]')!.click();
		await pane.updateComplete;
		const sent = vi.fn();
		pane.addEventListener(type, (event) => sent((event as CustomEvent).detail));
		const box = await write(pane, name, ' one two ');
		box.setSelectionRange(1, 4);
		expect(press(box, 'b')).toBe(true);
		await pane.updateComplete;
		expect(box.parentElement!.querySelector('.preview strong')!.textContent).toBe('one');
		press(box, 'Enter');
		const runs = [{ text: 'one', bold: true }, { text: ' two' }];
		expect(sent).toHaveBeenCalledWith({ ...extra, text: 'one two', runs });
		expect(box.value).toBe('');
		// The box is still written in: it starts anew, with its buttons and without a format.
		await write(pane, name, 'plain');
		press(box, 'Enter');
		expect(sent).toHaveBeenLastCalledWith({ ...extra, text: 'plain' });
	});

	it('undo and redo by key and by menu, and leave the host its own', async () => {
		const { pane } = await editing({}, LABELS);
		const host = vi.fn();
		document.body.addEventListener('keydown', host, { once: true });
		const box = await write(pane, 'new', 'one');
		box.setSelectionRange(0, 3);
		press(box, 'b');
		expect(press(box, 'z')).toBe(true);
		await pane.updateComplete;
		const strong = () => box.parentElement!.querySelector('.preview strong');
		expect([box.value, strong()]).toEqual(['one', null]);
		expect(press(box, 'z', { shiftKey: true })).toBe(true);
		await pane.updateComplete;
		expect(strong()).toBeTruthy();
		const undo = new InputEvent('beforeinput', { inputType: 'historyUndo', cancelable: true });
		box.dispatchEvent(undo);
		press(box, 'z');
		expect([undo.defaultPrevented, box.value]).toEqual([true, '']);
		press(box, 'y');
		expect(box.value).toBe('one');
		expect(host).not.toHaveBeenCalled();
	});

	it('have no buttons before they are used, or where the product has none', async () => {
		const { pane, root } = await editing({}, LABELS);
		root.querySelector<HTMLButtonElement>('[data-action="cancel"]')!.click();
		await pane.updateComplete;
		expect(root.querySelector('[data-format]')).toBeNull();
		pane.labels = {};
		await pane.updateComplete;
		root.querySelector<HTMLTextAreaElement>('textarea.new')!.focus();
		await new Promise((done) => setTimeout(done));
		expect(root.querySelector('[data-format]')).toBeNull();
	});
});
