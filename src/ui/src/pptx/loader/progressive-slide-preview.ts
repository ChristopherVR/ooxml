import type { PptxHandler, PptxHandlerLoadOptions } from 'ooxml-core/pptx';

import type { Translator } from '../i18n/translator';
import { resolveInitialSlideIndex } from '../render/viewer-root-options';

type MakePreview = typeof import('./progressive-slide-preview-view').makePreview;
type SlideProgress = Parameters<NonNullable<PptxHandlerLoadOptions['onSlideLoaded']>>[0];

// The loading view is transient. Keep its render work bounded independently of deck size.
export const PREVIEW_THUMBNAIL_COUNT = 6;
const SLICE_MS = 8;

interface PreviewOptions {
	getRoot(): HTMLElement | null | undefined;
	isCurrent(): boolean;
	translate: Translator;
	initialSlide?: number | undefined;
}

/** Keep the opening view separate from the editable model until the entire load succeeds. */
export function createProgressiveSlidePreview(options: PreviewOptions) {
	const pendingThumbnails: SlideProgress[] = [];
	let preview: ReturnType<MakePreview> | undefined;
	let sliceStart = 0;

	function checkCurrent(): void {
		if (!options.isCurrent()) {
			throw new DOMException('Presentation load superseded', 'AbortError');
		}
	}

	async function yieldIfNeeded(view: Window): Promise<void> {
		if (view.performance.now() - sliceStart >= SLICE_MS) {
			await idleTurn(view);
			checkCurrent();
			sliceStart = view.performance.now();
		}
	}

	return {
		async show(handler: PptxHandler, progress: SlideProgress): Promise<void> {
			checkCurrent();
			const { index, total } = progress;
			if (total < 2) {
				return;
			}
			if (!preview && index < resolveInitialSlideIndex(options.initialSlide, total)) {
				if (index < PREVIEW_THUMBNAIL_COUNT) {
					pendingThumbnails.push(progress);
				}
				return;
			}
			const host = options.getRoot()?.querySelector<HTMLElement>('[data-pptx-load-preview-host]');
			const view = host?.ownerDocument.defaultView;
			if (!host || !view) {
				return;
			}
			if (!preview) {
				// The view and its renderer load with the first preview (see that module).
				const { makePreview } = await import('./progressive-slide-preview-view');
				checkCurrent();
				preview = makePreview(host, options.translate, progress);
				await preview.addSlide(handler, progress, checkCurrent, async () => {
					await afterPaint(view);
					checkCurrent();
					sliceStart = view.performance.now();
				});
				for (const thumbnail of pendingThumbnails) {
					await yieldIfNeeded(view);
					await preview.addSlide(handler, thumbnail, checkCurrent);
				}
				pendingThumbnails.length = 0;
			} else {
				await preview.addSlide(handler, progress, checkCurrent);
			}
			if (index + 1 < total) {
				await yieldIfNeeded(view);
			}
			checkCurrent();
		},
		dispose(): void {
			pendingThumbnails.length = 0;
			preview?.dispose();
		},
	};
}

function afterPaint(view: Window): Promise<void> {
	return new Promise((resolve) => {
		// Two frames let the first slide actually paint. The timer keeps a
		// backgrounded document, where rAF can pause, from stalling the load.
		const timeout = view.setTimeout(() => {
			view.cancelAnimationFrame(frame);
			resolve();
		}, 100);
		let frame = view.requestAnimationFrame(() => {
			frame = view.requestAnimationFrame(() => {
				view.clearTimeout(timeout);
				resolve();
			});
		});
	});
}

function idleTurn(view: Window): Promise<void> {
	return new Promise((resolve) => {
		if (typeof view.requestIdleCallback === 'function') {
			view.requestIdleCallback(() => resolve(), { timeout: 32 });
		} else {
			view.setTimeout(resolve, 0);
		}
	});
}
