import { mount } from '@vue/test-utils';
import { editorThumbnailStep } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';

import SlidesPaneSidebar from './SlidesPaneSidebar.vue';

/**
 * SlidesPaneSidebar (Vue port of React's slide rail) - number-left thumbnails,
 * active highlight, Add Slide button, drag-reorder, and the slide context menu.
 */
function slide(id: string): PptxSlide {
	return { id, elements: [] } as unknown as PptxSlide;
}

const base = {
	slides: [slide('a'), slide('b'), slide('c')],
	activeIndex: 1,
	canvasSize: { width: 960, height: 540 },
	mediaDataUrls: new Map<string, string>(),
	canEdit: true,
};

describe('slidesPaneSidebar', () => {
	it('moves the shared active-row hook when the current page changes', async () => {
		const wrapper = mount(SlidesPaneSidebar, { props: base });
		await wrapper.setProps({ activeIndex: 2 });
		const rows = wrapper.findAll('[data-pptx-chrome="slide-row"]');
		expect(rows[1].attributes('aria-current')).toBeUndefined();
		expect(rows[2].attributes('aria-current')).toBe('true');
		expect(rows[2].get('[data-pptx-chrome="slide-number"]').text()).toBe('3');
		expect(wrapper.get('[data-pptx-chrome="slide-window"]').findAll('button')).toHaveLength(3);
	});

	it('preserves slide aspect ratio inside the shared desktop rail', () => {
		const wrapper = mount(SlidesPaneSidebar, { props: base });
		const rail = wrapper.get('[data-pptx-chrome="slides"]').element as HTMLElement;
		const frame = wrapper.get('[data-pptx-chrome="slide-frame"]').element as HTMLElement;
		expect(rail.style.width).toBe('180px');
		expect(frame.style.width).toBe('132px');
		expect(frame.style.height).toBe('74.25px');
	});

	it('renders one numbered row per slide', () => {
		const wrapper = mount(SlidesPaneSidebar, { props: base });
		const rows = wrapper.findAll('[aria-label^="Go to slide "]');
		expect(rows).toHaveLength(3);
		expect(rows[0].text()).toContain('1');
		expect(rows[2].text()).toContain('3');
	});

	it('marks the active slide with aria-current', () => {
		const wrapper = mount(SlidesPaneSidebar, { props: base });
		const rows = wrapper.findAll('[aria-label^="Go to slide "]');
		expect(rows[1].attributes('aria-current')).toBe('true');
		expect(rows[0].attributes('aria-current')).toBeUndefined();
	});

	it('emits select with the clicked index', async () => {
		const wrapper = mount(SlidesPaneSidebar, { props: base });
		await wrapper.findAll('[aria-label^="Go to slide "]')[2].trigger('click');
		expect(wrapper.emitted('select')?.[0]).toStrictEqual([2]);
	});

	it('emits add-slide from the bottom button', async () => {
		const wrapper = mount(SlidesPaneSidebar, { props: base });
		await wrapper.findAll('button').at(-1)!.trigger('click');
		expect(wrapper.emitted('add-slide')).toHaveLength(1);
	});

	it('emits reorder on drag + drop between rows', async () => {
		const wrapper = mount(SlidesPaneSidebar, { props: base });
		const rows = wrapper.findAll('[aria-label^="Go to slide "]');
		await rows[0].trigger('dragstart', { dataTransfer: {} });
		await rows[2].trigger('drop');
		expect(wrapper.emitted('reorder')?.[0]).toStrictEqual([{ from: 0, to: 2 }]);
	});

	it('dismisses the thumbnail menu when the host revokes editing', async () => {
		const wrapper = mount(SlidesPaneSidebar, { props: base, attachTo: document.body });
		try {
			const row = wrapper.get('[data-pptx-chrome="slide-row"]');
			const menu = () => document.querySelector('[data-pptx-slide-pane-context-menu]');
			await row.trigger('contextmenu');

			expect(menu()).not.toBeNull();

			await wrapper.setProps({ canEdit: false });

			expect(row.attributes('data-pptx-touch-press')).toBeUndefined();
			expect(menu()).toBeNull();

			await wrapper.setProps({ canEdit: true });

			expect(menu()).toBeNull();
		} finally {
			wrapper.unmount();
		}
	});

	it('hides the Add Slide button when not editable', () => {
		const wrapper = mount(SlidesPaneSidebar, { props: { ...base, canEdit: false } });
		expect(wrapper.findAll('button')).toHaveLength(3);
	});

	it('virtualizes thumbnail rows and scrolls the active item into the window', async () => {
		const slides = Array.from({ length: 100 }, (_, index) => slide(`s-${index}`));
		const wrapper = mount(SlidesPaneSidebar, { props: { ...base, slides, activeIndex: 80 } });
		await wrapper.vm.$nextTick();
		await wrapper.vm.$nextTick();
		expect(wrapper.find('[data-virtualized="true"]').exists()).toBeTruthy();
		expect(wrapper.findAll('[aria-label^="Go to slide "]').length).toBeLessThan(30);
		expect(wrapper.find('[data-slide-index="80"]').attributes('aria-current')).toBe('true');
	});

	it('follows scrolling in the next frame, building the rows that entered', async () => {
		const slides = Array.from({ length: 100 }, (_, index) => slide(`s-${index}`));
		const wrapper = mount(SlidesPaneSidebar, {
			props: { ...base, slides, activeIndex: 0 },
			attachTo: document.body,
		});
		await wrapper.vm.$nextTick();
		expect(wrapper.find('[data-slide-index="60"]').exists()).toBeFalsy();
		const list = wrapper.get('[data-pptx-chrome="slide-list"]').element as HTMLElement;
		list.scrollTop = 59 * editorThumbnailStep(960, 540);
		list.dispatchEvent(new Event('scroll'));
		await new Promise<void>((resolve) => {
			requestAnimationFrame(() => resolve());
		});
		await wrapper.vm.$nextTick();
		expect(wrapper.find('[data-slide-index="60"]').exists()).toBeTruthy();
		expect(wrapper.find('[data-slide-index="0"]').exists()).toBeFalsy();
		wrapper.unmount();
	});
});
