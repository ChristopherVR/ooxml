import { DEFAULT_VIEWER_OPTIONS } from 'ooxml-ui/pptx';
import { mount, unmount } from 'svelte';
import { expect, it, vi } from 'vitest';

import OptionsRibbonPane from './OptionsRibbonPane.svelte';

it('draws the shared customizer and hands on the layout it reports', () => {
	const target = document.createElement('div');
	const onlayoutchange = vi.fn();
	const options = {
		...DEFAULT_VIEWER_OPTIONS,
		ribbon: { hiddenTabIds: ['draw' as const], tabLayout: '' },
	};
	const instance = mount(OptionsRibbonPane, { target, props: { options, onlayoutchange } });
	const customizer = target.querySelector('pptx-ui-ribbon-customizer')!;
	expect(customizer.state!.layout.hiddenTabs).toEqual(['draw']);
	const { layout } = customizer.state!;
	customizer.dispatchEvent(
		new CustomEvent('office-ribbon-layout', { detail: { layout, reset: false } }),
	);
	expect(onlayoutchange).toHaveBeenCalledWith(layout);
	unmount(instance);
});

it('leaves the tabs the host hid out of the list', () => {
	const target = document.createElement('div');
	const instance = mount(OptionsRibbonPane, {
		target,
		props: { options: DEFAULT_VIEWER_OPTIONS, hiddenActions: ['home'], onlayoutchange: vi.fn() },
	});
	const { catalog } = target.querySelector('pptx-ui-ribbon-customizer')!.state!;
	expect(catalog.map(({ key }) => key)).not.toContain('home');
	unmount(instance);
});
