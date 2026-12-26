import { mount } from '@vue/test-utils';
import type { PptxSlide } from 'pptx-viewer-core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { nextTick } from 'vue';

import type { CanvasSize } from '../types';
import PresentationEndScreen from './PresentationEndScreen.vue';
import PresentationMode from './PresentationMode.vue';
import PresentationTouchControls from './PresentationTouchControls.vue';

/**
 * Issue #1138: an audience display mirrors the presenter. It mounts no show
 * toolbar, touch controls or menu, acts on none of its own slide clicks, and
 * its end screen neither offers nor acts on "click to exit".
 */
const canvasSize: CanvasSize = { width: 960, height: 540 };

function makeSlide(id: string): PptxSlide {
	return { id, rId: `r-${id}`, elements: [], backgroundColor: '#ffffff' } as unknown as PptxSlide;
}

function mountMode() {
	return mount(PresentationMode, {
		props: {
			slides: [makeSlide('s1'), makeSlide('s2')],
			canvasSize,
			mediaDataUrls: new Map<string, string>(),
			startIndex: 0,
		},
		attachTo: document.body,
	});
}

beforeEach(() => {
	vi.spyOn(document, 'hasFocus').mockReturnValue(true);
});

afterEach(() => {
	document.body.replaceChildren();
	window.history.replaceState(null, '', window.location.pathname);
	vi.restoreAllMocks();
});

describe('presentationMode slide-show chrome by role', () => {
	it('mounts the show toolbar and touch controls in an ordinary show', () => {
		const wrapper = mountMode();
		const overlay = document.querySelector('.pptx-vue-presentation');
		expect(overlay?.hasAttribute('data-pptx-audience')).toBeFalsy();
		expect(document.querySelector('pptx-ui-present-toolbar')).not.toBeNull();
		// The touch controls draw only on a coarse pointer, so check they are mounted.
		expect(wrapper.findComponent(PresentationTouchControls).exists()).toBeTruthy();
		wrapper.unmount();
	});

	it('leaves the toolbar and the touch controls out while the presenter console is up (#1176)', () => {
		const wrapper = mount(PresentationMode, {
			props: {
				slides: [makeSlide('s1')],
				canvasSize,
				mediaDataUrls: new Map<string, string>(),
				startIndex: 0,
				startInPresenterView: true,
			},
			attachTo: document.body,
		});
		expect(document.querySelector('[data-pptx-presenter-slide]')).not.toBeNull();
		expect(wrapper.findComponent(PresentationTouchControls).exists()).toBeFalsy();
		expect(document.querySelector('pptx-ui-present-toolbar')).toBeNull();
		wrapper.unmount();
	});

	it('leaves Space to the button of the console that Tab moved to', async () => {
		const wrapper = mount(PresentationMode, {
			props: {
				slides: [makeSlide('s1'), makeSlide('s2')],
				canvasSize,
				mediaDataUrls: new Map<string, string>(),
				startIndex: 0,
				startInPresenterView: true,
			},
			attachTo: document.body,
		});
		await nextTick();
		const button = document
			.querySelector('pptx-ui-presenter-console')!
			.shadowRoot!.querySelector<HTMLElement>('[data-pptx-presenter-control="pen"]')!;
		const isShowKey = (): boolean =>
			!button.dispatchEvent(
				new KeyboardEvent('keydown', { key: ' ', bubbles: true, composed: true, cancelable: true }),
			);
		document.body.dispatchEvent(new KeyboardEvent('keydown', { key: 'Tab', bubbles: true }));
		expect(isShowKey()).toBeFalsy();
		wrapper.unmount();
	});

	it('only mirrors in an audience display (#1138)', async () => {
		window.history.replaceState(null, '', '#pptx-audience&nonce=audience-test');
		const wrapper = mountMode();
		const overlay = document.querySelector('.pptx-vue-presentation');
		expect(overlay?.hasAttribute('data-pptx-audience')).toBeTruthy();
		expect(overlay?.classList.contains('pptx-audience')).toBeTruthy();
		expect(document.querySelector('pptx-ui-present-toolbar')).toBeNull();
		expect(wrapper.findComponent(PresentationTouchControls).exists()).toBeFalsy();

		overlay?.dispatchEvent(
			new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 10, clientY: 20 }),
		);
		document
			.querySelector('.pptx-vue-presentation-frame')
			?.dispatchEvent(new MouseEvent('click', { bubbles: true }));
		await nextTick();
		expect(document.querySelector('pptx-ui-context-menu')).toBeNull();
		expect(wrapper.emitted('slide-change')).toBeUndefined();
		wrapper.unmount();
	});
});

describe('presentationEndScreen', () => {
	it('offers and runs "click to exit" by default', async () => {
		const wrapper = mount(PresentationEndScreen);
		expect(wrapper.text()).toBe('End of slide show, click to exit.');
		await wrapper.trigger('click');
		expect(wrapper.emitted('exit')).toHaveLength(1);
	});

	it('is an inert caption in an audience display', async () => {
		const wrapper = mount(PresentationEndScreen, {
			props: { exits: false, labelKey: 'pptx.presentation.endOfSlideShowAudience' },
		});
		expect(wrapper.text()).toBe('End of slide show.');
		expect(wrapper.attributes('disabled')).toBeDefined();
		await wrapper.trigger('click');
		expect(wrapper.emitted('exit')).toBeUndefined();
	});
});
