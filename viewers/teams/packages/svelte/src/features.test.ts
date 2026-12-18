import { flushSync, mount, unmount } from 'svelte';
import { expect, it, vi } from 'vitest';
import {
	describeTeamsFeatures,
	type FeaturePage,
} from '../../web-component/src/test-support/features';
import Page from './features.fixture.svelte';

type Exports = Pick<FeaturePage, 'set'> & {
	getPresence: FeaturePage['presence'];
	getAssistant: FeaturePage['assistant'];
};

describeTeamsFeatures('Svelte', (host, initial) => {
	const page = mount(Page, { target: host, props: { initial } }) as unknown as Exports;
	return {
		set(patch) {
			page.set(patch);
			flushSync();
		},
		presence: () => page.getPresence(),
		assistant: () => page.getAssistant(),
		unmount: () => void unmount(page),
	};
});

it('presence is reactive in markup', async () => {
	const host = document.body.appendChild(document.createElement('div'));
	const props = {
		workspaceId: 'svelte-markup',
		userName: 'Ada',
		config: { mode: 'local' as const, iceServers: [] },
	};
	const initial = { show: true, props, defaults: null, assistant: {} };
	const page = mount(Page, { target: host, props: { initial } }) as unknown as Exports;
	const text = () => host.querySelector('output')!.textContent;
	await vi.waitFor(() => expect(text()).toMatch(/^(?!off)\w+ 1 0$/u));
	page.set({ show: false });
	await vi.waitFor(() => expect(text()).toBe('off 0 0'));
	void unmount(page);
});
