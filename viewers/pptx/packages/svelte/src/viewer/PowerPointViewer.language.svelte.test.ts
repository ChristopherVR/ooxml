import { flushSync, mount, unmount } from 'svelte';
import { expect, it } from 'vitest';

import PowerPointViewer from './PowerPointViewer.svelte';

it('names the display language on its root, for the interface fonts', () => {
	const target = document.createElement('div');
	document.body.appendChild(target);
	let locale = $state('ja');
	const props = {
		get locale() {
			return locale;
		},
	};
	const instance = mount(PowerPointViewer, { target, props });
	flushSync();
	const language = () =>
		target.querySelector<HTMLElement>('[data-pptx-theme-root]')!.dataset.officeLanguage;
	expect(language()).toBe('ja');
	locale = 'en';
	flushSync();
	expect(language()).toBe('en');
	void unmount(instance);
	target.remove();
});
