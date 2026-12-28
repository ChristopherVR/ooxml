// @vitest-environment jsdom
// What only Svelte does: it removes a block's elements while the block effect runs, where writing
// `$state` is an error, and a host may change one `$state` object in place.
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import type { useExcelAssistant, useExcelCollaboration } from '../../bindings/src/svelte';
import Page from './SvelteBlocks.fixture.svelte';

/** Runs `leaving` when its element leaves the page, as a host's own component might clean up. */
let leaving: () => void = () => undefined;
customElements.define(
	'leaving-neighbour',
	class extends HTMLElement {
		disconnectedCallback() {
			leaving();
		}
	},
);
const stopSharing = () => document.querySelector('xlsx-editor')?.stopCollaboration();

interface PageExports {
	sharing: ReturnType<typeof useExcelCollaboration>;
	assistant: ReturnType<typeof useExcelAssistant>;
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
	leaving = () => undefined;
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
const text = () =>
	document.querySelector('[data-testid="page"]')!.textContent.replace(/\s+/gu, ' ').trim();
const show = (next: boolean) => {
	page!.setShow(next);
	flushSync();
};

it('a host that keeps the state of a removed editor in $state sees no error', async () => {
	const { sharing } = open();
	await sharing.join({ roomId: 'svelte-page' });
	await vi.waitFor(() => expect(text()).toMatch(/^(?!off|none)(\w+) \1 edit$/u));
	leaving = stopSharing;
	show(false);
	expect(uncaught).toEqual([]);
	await vi.waitFor(() => expect(text()).toBe('off off none'));
}, 30_000);

it('the hooks follow a canvas through mount, unmount and remount by its handle', async () => {
	const { sharing, assistant } = open(true);
	expect(sharing.state).toMatchObject({ mounted: true, owner: 'none' });
	expect(assistant.state.targets).toEqual([{ id: 'xlsx', format: 'xlsx' }]);
	const options = { roomId: 'svelte-blocks' };
	await sharing.join(options);
	await vi.waitFor(() => expect(text()).toMatch(/^(?!off|none)(\w+) \1 \1$/u));
	const first = document.querySelector('xlsx-editor');
	leaving = stopSharing;
	show(false);
	expect(uncaught).toEqual([]);
	await vi.waitFor(() => expect(text()).toBe('off off off'));
	expect(sharing.state.mounted).toBe(false);
	expect(assistant.state.targets).toEqual([]);
	show(true);
	expect(sharing.state.mounted).toBe(true);
	expect(assistant.state.targets).toHaveLength(1);
	const second = document.querySelector('xlsx-editor')!;
	expect(second).not.toBe(first);
	expect(second.collaboration).toBe(options);
	expect(sharing.leave()).toBe(true);
}, 30_000);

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
