// @vitest-environment jsdom
// What only Svelte does: it removes a block's elements while the block effect runs, where writing
// `$state` is an error, and a host may change one `$state` object in place.
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import type { useWordAssistant, useWordCollaboration } from './runes.svelte';
import type { EditorHandle } from './runtime';
import Page from './SvelteBlocks.fixture.svelte';

interface PageExports {
	sharing: ReturnType<typeof useWordCollaboration>;
	assistant: ReturnType<typeof useWordAssistant>;
	storesHandle: EditorHandle;
	setShow(show: boolean): void;
	setMode(mode: 'review' | 'auto' | 'read-only'): void;
	setEditFiles(allowed: boolean): void;
}

// An error in an element's own callback reaches the window, not the test.
const uncaught: unknown[] = [];
const record = (event: ErrorEvent) => void uncaught.push(event.error);
let page: PageExports | undefined;
beforeEach(() => window.addEventListener('error', record));
afterEach(async () => {
	if (page) await unmount(page);
	page = undefined;
	window.removeEventListener('error', record);
	document.body.replaceChildren();
	expect(uncaught.splice(0)).toEqual([]);
});
function open(composed = false): PageExports {
	const target = document.body.appendChild(document.createElement('div'));
	page = mount(Page, { target, props: { composed } }) as unknown as PageExports;
	flushSync();
	return page;
}
/** What a reader sees: a line break in the template shows as one space. */
const text = (name: string) =>
	document.querySelector(`[data-testid="${name}"]`)!.textContent.replace(/\s+/gu, ' ').trim();
const show = (next: boolean) => {
	page!.setShow(next);
	flushSync();
};

it('a host that keeps the state of a removed editor in $state sees no error', async () => {
	const { sharing } = open();
	// Nobody is in the room, so it stays open but not synced, and the editor leaves it at once.
	void sharing.join({ roomId: 'svelte-page', intent: 'join' });
	await vi.waitFor(() => expect(text('page')).toMatch(/^(?!off|none)(\w+) \1 \1 \1$/u));
	show(false);
	await vi.waitFor(() => expect(text('page')).toBe('off off none none'));
	expect(uncaught).toEqual([]);
	show(true);
	await vi.waitFor(() => expect(text('page')).toMatch(/^(?!off|none)(\w+) \1 \1 \1$/u));
	expect(sharing.leave()).toBe(true);
});

it('the hooks follow a canvas through mount, unmount and remount by its handle', async () => {
	const { sharing, assistant, storesHandle } = open(true);
	expect(sharing.state).toMatchObject({ mounted: true, owner: 'none' });
	expect(assistant.state.targets).toEqual([{ id: 'docx', format: 'docx' }]);
	const options = { roomId: 'svelte-blocks', intent: 'join' as const };
	void sharing.join(options);
	storesHandle.element.collaboration = { ...options, roomId: 'svelte-block-stores' };
	const shared = /^(?!off|none)(\w+) \1 \1 \1 \1$/u;
	await vi.waitFor(() => expect(text('blocks')).toMatch(shared));
	const first = document.querySelector('docx-editor');
	show(false);
	await vi.waitFor(() => expect(text('blocks')).toBe('off off none off none'));
	expect(sharing.state).toMatchObject({ mounted: false, active: false });
	expect(assistant.state.targets).toEqual([]);
	expect(uncaught).toEqual([]);
	show(true);
	expect(sharing.state.mounted).toBe(true);
	expect(assistant.state.targets).toHaveLength(1);
	const second = document.querySelector('docx-editor')!;
	expect(second).not.toBe(first);
	expect(second.collaboration).toBe(options);
	expect(sharing.leave()).toBe(true);
});

it('the assistant follows options changed in place, down to the policy', () => {
	const { assistant, setMode, setEditFiles } = open();
	expect(assistant.state.mode).toBe('review');
	setMode('auto');
	// Until the change is applied the state and the decision are both still the old mode.
	expect(assistant.state.mode).toBe('review');
	flushSync();
	expect(assistant.state.mode).toBe('auto');
	setEditFiles(false);
	flushSync();
	expect(assistant.state.mode).toBe('read-only');
});
