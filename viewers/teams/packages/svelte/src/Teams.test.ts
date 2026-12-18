import { flushSync, mount, unmount } from 'svelte';
import { afterEach, expect, it, vi } from 'vitest';
import Host from './Teams.fixture.svelte';

afterEach(() => {
	document.body.replaceChildren();
	localStorage.clear();
});

// Vitest fails the run on an uncaught error: the workspace used to raise `state_unsafe_mutation` here.
it('reports its state while Svelte removes it from an {#if} block, and again once it is back', async () => {
	const target = document.body.appendChild(document.createElement('div'));
	const host = mount(Host, { target });
	const { setShow } = host as unknown as { setShow(next: boolean): void };
	const text = () => target.querySelector('output')!.textContent;
	await vi.waitFor(() => expect(text()).toBe('Ada Ada'));
	setShow(false);
	flushSync();
	await vi.waitFor(() => expect(text()).toBe('none none'));
	expect(target.querySelector('teams-app')).toBeNull();
	setShow(true);
	await vi.waitFor(() => expect(text()).toBe('Ada Ada'));
	await unmount(host);
});
