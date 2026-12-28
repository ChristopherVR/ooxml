// What only Svelte does: it removes a block's elements while the block effect runs, where writing
// `$state` is an error, and a host may change one `$state` object in place.
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import type { ViewerController } from 'ooxml-ui/visio';
import type {
	useVisioAssistant,
	useVisioCollaboration,
} from '../../bindings/src/viewer-state.svelte';
import Page from './SvelteBlocksHarness.svelte';

/** Runs `leaving` when its element leaves the page, as an editor's own clean-up does. */
let leaving: () => void = () => undefined;
customElements.define(
	'leaving-neighbour',
	class extends HTMLElement {
		disconnectedCallback() {
			leaving();
		}
	},
);

interface PageExports {
	sharing: ReturnType<typeof useVisioCollaboration>;
	assistant: ReturnType<typeof useVisioAssistant>;
	blockController: ViewerController;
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
function open(): PageExports {
	const target = document.body.appendChild(document.createElement('div'));
	page = mount(Page, { target }) as unknown as PageExports;
	flushSync();
	return page;
}
/** What a reader sees: a line break in the template shows as one space. */
const text = () => document.querySelector('output')!.textContent.replace(/\s+/gu, ' ').trim();

it('a host that keeps the state of a removed viewer in $state sees no error', async () => {
	const { sharing, setShow, blockController } = open();
	await sharing.join({ roomId: 'svelte-page' });
	await vi.waitFor(() => expect(text()).toMatch(/^0 0 1 1 1 (?!off)\w+$/u));
	const viewer = document.querySelector('visio-viewer')!;
	leaving = () => {
		viewer.controller.setZoom(2);
		blockController.setZoom(3);
	};
	setShow(false);
	flushSync();
	expect(uncaught).toEqual([]);
	await vi.waitFor(() => expect(text()).toBe('1 1 none none 3 off'));
	leaving = () => undefined;
	setShow(true);
	await vi.waitFor(() => expect(text()).toMatch(/^1 1 1 1 3 (?!off)\w+$/u));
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
