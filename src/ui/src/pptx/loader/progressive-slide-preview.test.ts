// @vitest-environment happy-dom
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it, vi } from 'vitest';

import { FONT_SET_CHANGE_EVENT } from '../../fonts/font-set-events';
import { loadPresentation } from '../dom/load-presentation';
import { createTranslator } from '../i18n';
import { createProgressiveSlidePreview } from './progressive-slide-preview';

const SAMPLE_DECK = resolve(__dirname, '../../../../../e2e/pptx/fixtures/sample-deck.pptx');

it.each([0, 3, 6])(
	'keeps the preview rail populated and isolated for initial slide %i',
	async (initialSlide) => {
		const root = document.createElement('div');
		const host = document.createElement('div');
		host.dataset.pptxLoadPreviewHost = '';
		document.body.append(root);
		const requestFrame = window.requestAnimationFrame.bind(window);
		let firstFrame: { hasSlide: boolean; thumbnailCount: number } | undefined;
		const frameSpy = vi.spyOn(window, 'requestAnimationFrame').mockImplementation((callback) => {
			const opening = host.querySelector('[data-pptx-opening-preview]');
			if (opening && !firstFrame) {
				firstFrame = {
					hasSlide: Boolean(opening.firstElementChild?.firstElementChild),
					thumbnailCount: opening.querySelectorAll('[data-pptx-preview-thumbnail]').length,
				};
			}
			return requestFrame(callback);
		});
		const preview = createProgressiveSlidePreview({
			getRoot: () => root,
			translate: createTranslator(),
			isCurrent: () => true,
			initialSlide,
		});
		try {
			const loaded = await loadPresentation(Uint8Array.from(readFileSync(SAMPLE_DECK)).buffer, {
				onSlideLoaded(handler, progress) {
					if (progress.index === initialSlide) root.append(host);
					return preview.show(handler, progress);
				},
			});
			try {
				expect(firstFrame).toEqual({ hasSlide: true, thumbnailCount: 0 });
				expect(host.querySelector('[data-pptx-opening-preview]')?.hasAttribute('aria-hidden')).toBe(
					true,
				);
				expect(host.querySelector('[data-element-id]')).toBeNull();
				expect(
					Array.from(
						host.querySelectorAll<HTMLElement>('[data-pptx-preview-thumbnail]'),
						(thumb) => thumb.dataset.pptxPreviewThumbnail,
					),
				).toEqual(['0', '1', '2', '3', '4', '5']);
				expect(loaded.slides).toHaveLength(7);
			} finally {
				loaded.handler.dispose();
			}
		} finally {
			frameSpy.mockRestore();
			preview.dispose();
			root.remove();
		}
		expect(host.childElementCount).toBe(0);
	},
);

it('draws the opening view again when the page fonts change, until it is disposed', async () => {
	const root = document.createElement('div');
	const host = document.createElement('div');
	host.dataset.pptxLoadPreviewHost = '';
	root.append(host);
	document.body.append(root);
	// Host fonts settling (or a webfont's `loadingdone`) reach the view through the set's events.
	const fonts = new EventTarget();
	const own = Object.getOwnPropertyDescriptor(document, 'fonts');
	Object.defineProperty(document, 'fonts', { configurable: true, value: fonts });
	const preview = createProgressiveSlidePreview({
		getRoot: () => root,
		translate: createTranslator(),
		isCurrent: () => true,
	});
	try {
		const loaded = await loadPresentation(Uint8Array.from(readFileSync(SAMPLE_DECK)).buffer, {
			onSlideLoaded: (handler, progress) => preview.show(handler, progress),
		});
		loaded.handler.dispose();
		const stage = () =>
			host.querySelector('[data-pptx-preview-thumbnail="0"]')?.firstElementChild ?? null;
		const first = stage();
		expect(first).not.toBeNull();
		fonts.dispatchEvent(new Event(FONT_SET_CHANGE_EVENT));
		await vi.waitFor(() => expect(stage()).not.toBe(first));
		expect(stage()?.outerHTML).toBe(first?.outerHTML);

		const slot = host.querySelector('[data-pptx-preview-thumbnail="0"]');
		const second = stage();
		preview.dispose();
		fonts.dispatchEvent(new Event('loadingdone'));
		await new Promise((resolve) => requestAnimationFrame(resolve));
		expect(slot?.firstElementChild).toBe(second);
	} finally {
		preview.dispose();
		if (own) Object.defineProperty(document, 'fonts', own);
		else Reflect.deleteProperty(document, 'fonts');
		root.remove();
	}
});
