// @vitest-environment jsdom
/** The controls of Keep Slides Updated: ribbon, dialog, slide show toolbar and Presenter View. */
import { afterEach, beforeAll, beforeEach, expect, it, vi } from 'vitest';

import { createLiveShow, type LiveShow } from '../render/controller/live-show';
import { createViewerOptionsStore, type ViewerOptionsStore } from '../render';
import { commitKeepSlidesUpdated, registerPptxWebControls } from './index';

let root: HTMLElement;
let options: ViewerOptionsStore;
let show: LiveShow;
let isWaiting = false;
let isShared = false;
const updateShow = vi.fn();

beforeAll(registerPptxWebControls);
beforeEach(() => {
	isWaiting = false;
	isShared = false;
	updateShow.mockClear();
	root = document.body.appendChild(document.createElement('div'));
	options = createViewerOptionsStore({ persist: false });
	show = createLiveShow({
		root: () => root,
		options: () => options,
		translate: (key) => key.replace('pptx.slideShow.', ''),
		state: () => ({
			isShared,
			...(!isShared && { status: { state: 'on', waiting: isWaiting }, canUpdateShow: true }),
		}),
		updateShow,
	});
	show.changed();
});
afterEach(() => {
	show.stop();
	document.body.replaceChildren();
});

const isKept = () => options.getOptions().advanced.slideShowKeepUpdated;
const control = (host: Element, name: string) =>
	host.shadowRoot!.querySelector<HTMLButtonElement>(`[data-pptx-live-show="${name}"]`)!;
const present = () =>
	show.start({ stage: () => null, slideId: () => 'a', changing: () => undefined });

it('changes the setting from the ribbon, also in a presentation that is read-only', () => {
	const ribbon = document.createElement('pptx-ui-slide-show-options');
	ribbon.setAttribute('disabled', '');
	Object.assign(ribbon, { labels: { keepUpdated: 'Keep' } });
	root.append(ribbon);
	const change = vi.fn();
	ribbon.addEventListener('show-options-change', change);
	const box = ribbon.shadowRoot!.querySelector<HTMLElement & { checked: boolean }>(
		'[aria-label="Keep"]',
	)!;
	expect(box.checked).toBe(true);
	box.click();
	expect([isKept(), box.checked]).toEqual([false, false]);
	expect(change).not.toHaveBeenCalled();
	isShared = true;
	show.changed();
	expect(box).toMatchObject({ checked: true, disabled: true });
});

it('keeps the choice of the dialog until OK', async () => {
	const box = document.createElement('pptx-ui-keep-slides-updated');
	document.body.append(box);
	await (box as unknown as { updateComplete: Promise<unknown> }).updateComplete;
	const checkbox = box.shadowRoot!.querySelector<HTMLElement & { checked: boolean }>(
		'pptx-ui-checkbox',
	)!;
	// Not a click: jsdom sends the click of a control in its label round and round.
	checkbox.checked = false;
	checkbox.dispatchEvent(new Event('change', { bubbles: true }));
	expect(isKept()).toBe(true);
	commitKeepSlidesUpdated();
	expect(isKept()).toBe(false);
	// Nothing was chosen since.
	options.setValue('advanced', 'slideShowKeepUpdated', true);
	commitKeepSlidesUpdated();
	expect(isKept()).toBe(true);
});

it.each(['pptx-ui-presenter-console', 'pptx-ui-present-toolbar'])(
	'offers a version that waits in %s',
	(tag) => {
		const host = root.appendChild(document.createElement(tag));
		const update = control(host, 'update-slides');
		expect(update.hidden).toBe(true);
		isWaiting = true;
		const end = present();
		expect(update).toMatchObject({ hidden: false, textContent: 'updateSlides' });
		expect(host.shadowRoot!.querySelector('.live-status')!.textContent).toBe('updateWaiting');
		update.click();
		expect(updateShow).toHaveBeenCalledOnce();
		// The focus stays in the show when the pressed button is gone, so its keys go on working.
		update.focus();
		end();
		expect(update.hidden).toBe(true);
		expect(document.activeElement).toBe(host);
	},
);

it('has the setting in Presenter View, where the keys of the show do not get it', () => {
	const host = root.appendChild(document.createElement('pptx-ui-presenter-console'));
	const toggle = control(host, 'keep-updated');
	expect(toggle.getAttribute('aria-pressed')).toBe('true');
	const nextSlide = vi.fn();
	document.addEventListener('keydown', nextSlide);
	toggle.dispatchEvent(new KeyboardEvent('keydown', { key: ' ', bubbles: true, composed: true }));
	document.removeEventListener('keydown', nextSlide);
	expect(nextSlide).not.toHaveBeenCalled();
	toggle.click();
	expect(isKept()).toBe(false);
	expect(toggle.getAttribute('aria-pressed')).toBe('false');
	isShared = true;
	show.changed();
	expect(toggle.hidden).toBe(true);
});
