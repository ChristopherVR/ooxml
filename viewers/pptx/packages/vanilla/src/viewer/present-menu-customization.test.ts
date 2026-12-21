// @vitest-own-worker: mounts the full viewer and rebuilds its chrome.
import { afterEach, describe, expect, it } from 'vitest';

import { destroyMounted, mount, storeOf } from './region-customization.test-support';

afterEach(destroyMounted);

describe('customizing the Present menu', () => {
	it('keeps the fullscreen root mounted and updates the menu on return to the editor', () => {
		const { container, viewer } = mount();
		const menu = () => container.querySelector('.pptxv-present-split [role="menu"]')!;
		const before = menu();

		expect(before.textContent).toContain('Subtitles');

		storeOf(viewer).set({ presenting: true });
		viewer.hideRibbonGroup('slideShow.captions');

		expect(menu()).toBe(before);

		storeOf(viewer).set({ presenting: false });

		expect(menu().textContent).not.toContain('Subtitles');
	});

	it('updates individual commands and separators as the host changes the ribbon', () => {
		const { container, viewer } = mount({
			readOnly: true,
			hiddenActions: ['broadcast'],
			customization: { ribbon: { hiddenGroups: ['slideShow.setUp', 'slideShow.captions'] } },
		});
		const menu = () => container.querySelector('.pptxv-present-split [role="menu"]')!;
		const labels = () =>
			Array.from(menu().querySelectorAll('[role="menuitem"]'), (item) => item.textContent);

		expect(labels()).toStrictEqual(['Present', 'Presenter View']);
		expect(menu().querySelector('.pptxv-primary-menu-sep')).toBeNull();

		viewer.showRibbonGroup('slideShow.setUp');
		viewer.hideRibbonControl('slideShow.setUp.rehearseTimings');

		expect(labels()).toStrictEqual(['Present', 'Presenter View', 'Set Up Slide Show']);

		viewer.showRibbonGroup('slideShow.captions');
		viewer.hideRibbonControl('slideShow.setUp.setUpSlideShow');

		expect(labels()).toStrictEqual(['Present', 'Presenter View', 'Subtitles']);
		expect(menu().querySelectorAll('.pptxv-primary-menu-sep')).toHaveLength(1);

		viewer.hideRibbonControl('slideShow.captions.subtitles');

		expect(labels()).toStrictEqual(['Present', 'Presenter View']);
	});
});
