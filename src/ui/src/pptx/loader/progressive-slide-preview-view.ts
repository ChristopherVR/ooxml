/**
 * The opening view of a progressive load (`progressive-slide-preview.ts`): the first slide shown
 * large and the first thumbnails, drawn with the DOM slide renderer while the rest of the deck
 * parses. Loaded with the renderer on the first preview, so a load that never shows one (a short
 * deck, a binding without a preview host) never downloads it.
 *
 * The preview does not wait for the host's fonts (`fonts`) or a deck's webfonts: holding the
 * first paint for them (up to `HOST_FONTS_WAIT_MS`, 3 s, for a slow URL entry) would defeat a
 * view whose job is to show something at once. It draws with what the page has and redraws what
 * it drew when the page's faces change (`onFontSetChange`: host fonts settling, removed or
 * replaced, and webfonts finishing with `loadingdone`), once per frame, so the measured text
 * (tracking, baselines, WordArt outlines) describes the faces the deck is then shown with.
 *
 * @module loader/progressive-slide-preview-view
 */
import type { PptxHandler, PptxHandlerLoadOptions } from 'ooxml-core/pptx';

import { onFontSetChange } from '../../fonts/font-set-events';
import { onPptxChartEngine } from '../dom/chart-engine';
import { createLazyChartRegistry } from '../dom/elements';
import { renderSlideStage } from '../dom/slide-stage';
import type { Translator } from '../i18n/translator';
import { PREVIEW_THUMBNAIL_COUNT } from './progressive-slide-preview';
import { resolveImageUrls } from './resolve-image-urls';

type SlideProgress = Parameters<NonNullable<PptxHandlerLoadOptions['onSlideLoaded']>>[0];

/** Build the opening view in `host` for a deck of `progress.total` slides. */
export function makePreview(host: HTMLElement, t: Translator, progress: SlideProgress) {
	const doc = host.ownerDocument;
	const view = doc.defaultView;
	const root = doc.createElement('div');
	const canvas = doc.createElement('div');
	const rail = doc.createElement('div');
	const registry = createLazyChartRegistry();
	const size = { width: progress.width, height: progress.height };
	/** What each drawn slot shows, so a change of the page's faces can draw it again. */
	const drawn = new Map<HTMLElement, () => void>();
	let frame: number | undefined;
	const unwatchFonts = onFontSetChange(doc.fonts, () => {
		if (frame !== undefined || !view) return;
		frame = view.requestAnimationFrame(() => {
			frame = undefined;
			for (const redraw of drawn.values()) redraw();
		});
	});
	// A chart drawn before the chart engine loaded is drawn again when it has.
	const unwatchCharts = onPptxChartEngine(() => {
		for (const redraw of drawn.values()) redraw();
	});
	const thumbs = Array.from({ length: Math.min(progress.total, PREVIEW_THUMBNAIL_COUNT) }, () => {
		const slot = doc.createElement('div');
		slot.style.background = 'var(--office-surface, #fff)';
		slot.style.overflow = 'hidden';
		rail.append(slot);
		return slot;
	});
	root.inert = true;
	root.setAttribute('aria-hidden', 'true');
	root.dataset.pptxOpeningPreview = '';
	root.style.cssText = 'display:grid;justify-items:center;gap:8px;padding:8px;max-width:100%';
	rail.style.cssText = 'display:flex;gap:6px;overflow:hidden;max-width:100%';
	root.append(canvas, rail);

	async function addSlide(
		handler: PptxHandler,
		{ slide, index }: SlideProgress,
		checkCurrent: () => void,
		waitForOpeningPaint?: () => Promise<void>,
	): Promise<void> {
		const thumb = thumbs[index];
		if ((!waitForOpeningPaint && !thumb) || size.width <= 0 || size.height <= 0) {
			return;
		}
		const [resolved] = await resolveImageUrls(handler, [slide]);
		checkCurrent();
		const available = Math.max(1, host.clientWidth - 24);
		const thumbWidth = Math.min(96, (available - 6 * (thumbs.length - 1)) / thumbs.length);
		const thumbnailScale = Math.min(Math.max(1, thumbWidth) / size.width, 56 / size.height);
		const draw = (slot: HTMLElement, scale: number) => {
			const paint = () => {
				slot.replaceChildren(
					renderSlideStage({
						document: doc,
						slide: resolved ?? slide,
						canvasSize: size,
						mediaDataUrls: new Map(),
						registry,
						t,
						scale,
						exposeElementIds: false,
						...(progress.theme?.colorScheme && { colorScheme: progress.theme.colorScheme }),
						...(progress.theme?.fontScheme && { fontScheme: progress.theme.fontScheme }),
						...(progress.theme?.formatScheme && { formatScheme: progress.theme.formatScheme }),
					}),
				);
			};
			slot.style.width = `${size.width * scale}px`;
			slot.style.height = `${size.height * scale}px`;
			paint();
			drawn.set(slot, paint);
		};
		if (waitForOpeningPaint) {
			draw(canvas, Math.min(1, available / size.width, 320 / size.height));
			for (const slot of thumbs) {
				slot.style.width = `${size.width * thumbnailScale}px`;
				slot.style.height = `${size.height * thumbnailScale}px`;
			}
			host.append(root);
			await waitForOpeningPaint();
		}
		if (thumb) {
			draw(thumb, thumbnailScale);
			thumb.dataset.pptxPreviewThumbnail = String(index);
		}
	}

	return {
		addSlide,
		dispose: () => {
			unwatchFonts();
			unwatchCharts();
			if (frame !== undefined) view?.cancelAnimationFrame(frame);
			drawn.clear();
			root.remove();
		},
	};
}
