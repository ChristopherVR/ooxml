import type { PptxHandler, PptxHandlerLoadOptions, PptxSlide } from 'ooxml-core/pptx';

import type { Translator } from '../i18n/translator';
import { forgetFailedRecovery } from '../render/autosave-recovery';
import { readOnlyRecommendation } from '../render/read-only-recommendation';
import { resolveInitialSlideIndex } from '../render/viewer-root-options';
import type { ProgressiveOpenHost, ProgressiveOpenSession } from './progressive-open-session';

type MakePreview = typeof import('./progressive-slide-preview-view').makePreview;
type SlideProgress = Parameters<NonNullable<PptxHandlerLoadOptions['onSlideLoaded']>>[0];

// The loading view is transient. Keep its render work bounded independently of deck size.
export const PREVIEW_THUMBNAIL_COUNT = 6;
const SLICE_MS = 8;
/**
 * A deck this long opens for editing while the rest of it parses, when the binding can do that
 * (`editor`). A shorter one parses about as fast as an editor mounts, so it opens whole, and so
 * does one that recommends opening read-only.
 */
export const PROGRESSIVE_OPEN_MIN_SLIDES = 40;

/**
 * A long deck opens for editing before all of it has parsed. `editable`: its first slides can be
 * edited, the rest still loads. `incomplete`: the load then failed, and the deck stays open, since
 * it had been edited; it never becomes whole and cannot be saved over the file.
 */
export type PartialLoadState = 'editable' | 'incomplete';

interface PreviewOptions {
	getRoot(): HTMLElement | null | undefined;
	isCurrent(): boolean;
	translate: Translator;
	initialSlide?: number | undefined;
	/** What is being loaded, as the binding was given it: a restored recovery copy is known by it. */
	source?: unknown;
	/** Lets a long deck open for editing early; its Blob URLs go into `blobUrls`. */
	editor?: (ProgressiveOpenHost & { blobUrls: string[] }) | undefined;
	/** The viewer's host wants to know (`onPartialLoad`). */
	onPartialLoad?: ((state: PartialLoadState) => void) | undefined;
}

/**
 * What a load shows before it has finished: an opening view kept apart from the editable model, or,
 * for a long deck, the editor itself (`editor`, `progressive-open-session.ts`).
 */
export function createProgressiveSlidePreview(options: PreviewOptions) {
	const pendingThumbnails: SlideProgress[] = [];
	let preview: ReturnType<MakePreview> | undefined;
	let sliceStart = 0;
	/** Decided at the first slide; `null` keeps to the opening view. */
	let session: ProgressiveOpenSession | null | undefined;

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
			if (session === undefined) {
				const { editor } = options;
				session = null;
				if (
					editor &&
					total >= PROGRESSIVE_OPEN_MIN_SLIDES &&
					!readOnlyRecommendation(progress.readOnlyMarks).defaultReadOnly &&
					editor.allowed()
				) {
					const { createProgressiveOpenSession } = await import('./progressive-open-session');
					checkCurrent();
					session = createProgressiveOpenSession({
						handler,
						source: options.source,
						host: {
							...editor,
							open(opening) {
								editor.open(opening);
								options.onPartialLoad?.('editable');
							},
						},
						blobUrls: editor.blobUrls,
						getRoot: options.getRoot,
						translate: options.translate,
						total,
						first: resolveInitialSlideIndex(options.initialSlide, total),
						checkCurrent,
					});
				}
			}
			if (session) {
				await session.arrive(progress);
				checkCurrent();
				await yieldIfNeeded(options.getRoot()?.ownerDocument.defaultView ?? window);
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
		/** See `ProgressiveOpenSession.settle`; `undefined` when the editor did not open early. */
		async settle(loaded: readonly PptxSlide[]) {
			return session?.settle(loaded);
		},
		/** See `ProgressiveOpenSession.keep`: call it when the load has failed. */
		async keep(release: () => void): Promise<boolean> {
			const kept = (await session?.keep(release)) ?? false;
			// The binding shows no error, by which the recovery offer would see that it failed.
			if (kept) {
				forgetFailedRecovery(options.source);
				options.onPartialLoad?.('incomplete');
			}
			return kept;
		},
		dispose(): void {
			pendingThumbnails.length = 0;
			preview?.dispose();
			session?.dispose();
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
