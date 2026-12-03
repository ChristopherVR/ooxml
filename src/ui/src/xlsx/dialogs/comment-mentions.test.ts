// @vitest-environment jsdom
import type { PeopleDirectoryProvider } from 'ooxml-core/embedding';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
	clickButton,
	createTestContext,
	dialogEl,
	inputByLabel,
	pressKey,
	setValue,
	tick,
} from '../commands/test-support';
import { provideCustomization, resolveExcelCustomization } from '../customization';
import { MENTION_SEARCH_DELAY } from './mention-box';
import { registerSimpleDialogs } from './simple';
import { createWorkbook } from 'ooxml-core/xlsx';

afterEach(() => (document.body.innerHTML = ''));

const people = [
	{ id: 'a', displayName: 'Ada Lovelace', userId: 'ada@example.com', providerId: 'AD' },
	{ id: 'g', displayName: 'Grace Hopper', email: 'grace@example.com' },
];
const directory = (): PeopleDirectoryProvider & { search: ReturnType<typeof vi.fn> } => ({
	search: vi.fn(async ({ query }: { query: string }) =>
		people.filter((p) => p.displayName.toLowerCase().includes(query)),
	),
});

function setup(provider?: PeopleDirectoryProvider) {
	const ctx = createTestContext(createWorkbook({ sheets: ['Sheet1'] }));
	registerSimpleDialogs(ctx);
	if (provider) {
		const resolved = resolveExcelCustomization({ people: provider });
		provideCustomization(ctx, () => resolved);
	}
	return ctx;
}

const search = () => new Promise<void>((resolve) => setTimeout(resolve, MENTION_SEARCH_DELAY + 40));

function type(area: HTMLTextAreaElement, text: string) {
	area.value = text;
	area.setSelectionRange(text.length, text.length);
	area.dispatchEvent(new Event('input', { bubbles: true }));
}

describe('@mentions in the comment box', () => {
	it('keeps @ as plain text without a directory', async () => {
		const ctx = setup();
		ctx.select('A1');
		const result = ctx.dialogs.open('comment');
		const area = inputByLabel<HTMLTextAreaElement>(dialogEl(ctx, 'comment'), 'Comment');
		type(area, 'hi @ada');
		await search();
		expect(area.getAttribute('aria-autocomplete')).toBeNull();
		expect(ctx.root.querySelector('[role="listbox"]')).toBeNull();
		clickButton(dialogEl(ctx, 'comment'), 'OK');
		await result;
		expect(ctx.workbook()!.sheets[0]!.comments[0]!.mentions).toBeUndefined();
	});

	it('opens an accessible list, picks with Enter and records the mention', async () => {
		const provider = directory();
		const ctx = setup(provider);
		ctx.select('A1');
		const result = ctx.dialogs.open('comment');
		const dialog = dialogEl(ctx, 'comment');
		const area = inputByLabel<HTMLTextAreaElement>(dialog, 'Comment');
		expect(area.getAttribute('aria-autocomplete')).toBe('list');
		type(area, 'Hi @gra');
		await search();
		const list = dialog.querySelector('[role="listbox"]') as HTMLElement;
		expect(list.hidden).toBe(false);
		expect(provider.search.mock.calls[0]![0].query).toBe('gra');
		const options = list.querySelectorAll('[role="option"]');
		expect(options).toHaveLength(1);
		expect(area.getAttribute('aria-controls')).toBe(list.id);
		expect(area.getAttribute('aria-activedescendant')).toBe(options[0]!.id);
		pressKey(area, 'Enter');
		expect(area.value).toBe('Hi @Grace Hopper ');
		expect(list.hidden).toBe(true);
		expect(area.hasAttribute('aria-controls')).toBe(false);
		clickButton(dialog, 'OK');
		await result;
		expect(ctx.workbook()!.sheets[0]!.comments[0]).toMatchObject({
			text: 'Hi @Grace Hopper ',
			mentions: [{ start: 3, length: 13, name: 'Grace Hopper' }],
		});
	});

	it('moves with the arrow keys, closes on Escape and drops a mention whose label is edited', async () => {
		const ctx = setup(directory());
		ctx.select('A1');
		const result = ctx.dialogs.open('comment');
		const dialog = dialogEl(ctx, 'comment');
		const area = inputByLabel<HTMLTextAreaElement>(dialog, 'Comment');
		type(area, '@');
		await search();
		const options = () => dialog.querySelectorAll('[role="option"]');
		expect(options()).toHaveLength(2);
		pressKey(area, 'ArrowDown');
		expect(options()[1]!.getAttribute('aria-selected')).toBe('true');
		pressKey(area, 'ArrowUp');
		expect(options()[0]!.getAttribute('aria-selected')).toBe('true');
		pressKey(area, 'Escape');
		expect(dialog.querySelector('[role="listbox"]')!.hasAttribute('hidden')).toBe(true);
		type(area, '@');
		await search();
		pressKey(area, 'Tab');
		expect(area.value).toBe('@Ada Lovelace ');
		// Editing inside the label turns the mention into plain text.
		type(area, '@Ada Lovlace ');
		clickButton(dialog, 'OK');
		await result;
		expect(ctx.workbook()!.sheets[0]!.comments[0]!.mentions).toBeUndefined();
	});

	it('survives an edit before it and ignores a failing or stale provider', async () => {
		const ctx = setup({
			search: ({ query }) => {
				if (query === 'x') throw new Error('down');
				return people;
			},
		});
		ctx.select('A1');
		const result = ctx.dialogs.open('comment');
		const dialog = dialogEl(ctx, 'comment');
		const area = inputByLabel<HTMLTextAreaElement>(dialog, 'Comment');
		type(area, '@x');
		await search();
		expect(dialog.querySelector('[role="listbox"]')!.hasAttribute('hidden')).toBe(true);
		setValue(area, '');
		type(area, '@');
		await search();
		(dialog.querySelectorAll('[role="option"]')[0] as HTMLElement).click();
		type(area, 'So, @Ada Lovelace ');
		clickButton(dialog, 'OK');
		await result;
		expect(ctx.workbook()!.sheets[0]!.comments[0]!.mentions).toEqual([
			{ start: 4, length: 13, name: 'Ada Lovelace', userId: 'ada@example.com', providerId: 'AD' },
		]);
	});

	it('keeps the dialog open when Escape closes the list', async () => {
		const ctx = setup(directory());
		ctx.select('A1');
		void ctx.dialogs.open('comment');
		const dialog = dialogEl(ctx, 'comment');
		const area = inputByLabel<HTMLTextAreaElement>(dialog, 'Comment');
		type(area, '@');
		await search();
		pressKey(area, 'Escape');
		expect(ctx.root.querySelector('[data-dialog="comment"]')).not.toBeNull();
	});

	it('ignores a stale answer and aborts the superseded search', async () => {
		const pending: Array<{ signal: AbortSignal; resolve: (value: unknown[]) => void }> = [];
		const ctx = setup({
			search: ({ signal }) =>
				new Promise((resolve) => {
					pending.push({ signal, resolve: resolve as (value: unknown[]) => void });
				}) as never,
		});
		ctx.select('A1');
		void ctx.dialogs.open('comment');
		const dialog = dialogEl(ctx, 'comment');
		const area = inputByLabel<HTMLTextAreaElement>(dialog, 'Comment');
		type(area, '@a');
		await search();
		type(area, '@ad');
		await search();
		expect(pending).toHaveLength(2);
		expect(pending[0]!.signal.aborted).toBe(true);
		pending[1]!.resolve([{ id: 'ada', displayName: 'Ada' }]);
		await tick();
		pending[0]!.resolve([{ id: 'old', displayName: 'Old' }]);
		await tick();
		const options = dialog.querySelectorAll('[role="option"]');
		expect([...options].map((o) => o.textContent)).toEqual(['Ada']);
	});

	it('waits for the pause before asking the directory and ignores keys during composition', async () => {
		const provider = directory();
		const ctx = setup(provider);
		ctx.select('A1');
		void ctx.dialogs.open('comment');
		const dialog = dialogEl(ctx, 'comment');
		const area = inputByLabel<HTMLTextAreaElement>(dialog, 'Comment');
		area.dispatchEvent(new Event('compositionstart'));
		type(area, '@a');
		type(area, '@ad');
		expect(provider.search).not.toHaveBeenCalled();
		area.dispatchEvent(new Event('compositionend'));
		type(area, '@ad');
		await search();
		expect(provider.search).toHaveBeenCalledTimes(1);
		const options = dialog.querySelectorAll('[role="option"]');
		expect(options).toHaveLength(1);
		area.dispatchEvent(
			new KeyboardEvent('keydown', {
				key: 'Enter',
				isComposing: true,
				bubbles: true,
				cancelable: true,
			}),
		);
		expect(area.value).toBe('@ad');
	});

	it('searches again when the caret moves into an @ token', async () => {
		const provider = directory();
		const ctx = setup(provider);
		ctx.select('A1');
		void ctx.dialogs.open('comment');
		const dialog = dialogEl(ctx, 'comment');
		const area = inputByLabel<HTMLTextAreaElement>(dialog, 'Comment');
		type(area, '@gr and');
		await search();
		expect(dialog.querySelector('[role="listbox"]')!.hasAttribute('hidden')).toBe(true);
		area.setSelectionRange(3, 3);
		area.dispatchEvent(new KeyboardEvent('keyup', { key: 'ArrowLeft', bubbles: true }));
		await search();
		expect(provider.search.mock.calls.at(-1)![0].query).toBe('gr');
		expect(dialog.querySelectorAll('[role="option"]')).toHaveLength(1);
	});
});
