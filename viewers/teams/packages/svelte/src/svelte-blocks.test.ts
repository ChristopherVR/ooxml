// What only Svelte does: it removes a block's elements while the block effect runs, where writing
// `$state` is an error, and a host may change one `$state` object in place.
import { flushSync, mount, unmount } from 'svelte';
import type { TeamsState } from 'ooxml-core/teams';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import type { TeamsStateSource, useTeamsAssistant, useTeamsCollaboration } from './runtime';
import Page from './SvelteBlocks.fixture.svelte';

interface PageExports {
	assistant: ReturnType<typeof useTeamsAssistant>;
	presence: ReturnType<typeof useTeamsCollaboration>;
	setShow(show: boolean): void;
	setSource(source: TeamsStateSource | null): void;
	setMode(mode: 'review' | 'auto' | 'read-only'): void;
	setEditFiles(allowed: boolean): void;
}

// An error in an element's own callback reaches the window, not the test.
const uncaught: unknown[] = [];
const record = (event: ErrorEvent) => void uncaught.push(event.error);
let page: PageExports;
beforeEach(() => {
	window.addEventListener('error', record);
	const target = document.body.appendChild(document.createElement('div'));
	page = mount(Page, { target }) as unknown as PageExports;
	flushSync();
});
afterEach(async () => {
	await unmount(page as unknown as Record<string, unknown>);
	window.removeEventListener('error', record);
	document.body.replaceChildren();
	localStorage.clear();
	expect(uncaught.splice(0)).toEqual([]);
});
const text = () => document.querySelector('output')!.textContent;

it('a host that keeps the state of a removed workspace in $state sees no error', async () => {
	await vi.waitFor(() => expect(text()).toMatch(/^client Ada/u));
	page.setShow(false);
	flushSync();
	await vi.waitFor(() => expect(text()).toBe('gone none true'));
	expect(uncaught).toEqual([]);
	page.setShow(true);
	await vi.waitFor(() => expect(text()).toBe('client Ada true'));
});

it('presence read outside an effect follows a source that goes back to the first one', () => {
	const state = {
		status: 'connected',
		mode: 'server',
		moderator: false,
		people: [],
		schema: { state: 'ok' },
	} as unknown as TeamsState;
	const source: TeamsStateSource = { getState: () => state, subscribe: () => () => undefined };
	expect(page.presence.state.status).toBe('off');
	page.setSource(source);
	expect(page.presence.state.status).toBe('connected');
	page.setSource(null);
	expect(page.presence.state.status).toBe('off');
});

it('the assistant follows options changed in place, down to the policy', () => {
	const { assistant } = page;
	expect(assistant.state.mode).toBe('review');
	page.setMode('auto');
	flushSync();
	expect(assistant.state.mode).toBe('auto');
	page.setEditFiles(false);
	flushSync();
	expect(assistant.state.mode).toBe('read-only');
});
