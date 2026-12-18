import {
	formatMobileElapsed,
	mobileNextThumbSize,
	mobilePresenterInkRequest,
	mobilePresenterInkViewState,
	mobilePresenterLayout,
	mobileSlideCounter,
	nextPresentedSlide,
	observeViewportClientSize,
	PRESENTER_LAYOUT_METRICS,
	presenterConsoleCssVars,
	PRESENTER_RAIL_LABEL_KEYS,
	presenterNextDisabled,
	presenterPrevDisabled,
	registerPptxWebControls,
} from 'ooxml-ui/pptx';
import type {
	MobilePresenterRegionStyle,
	PptxUiPresenterConsoleElement,
	PresentationSnapshot,
	PresenterConsoleRequestEvent,
	ViewportClientSize,
} from 'ooxml-ui/pptx';

import { disposePptxRenderStage } from '../render';
import { createIcon } from '../ui/icons';
import { buildPresenterNavigator } from './presenter-navigator';
import { paintPresenterNotes } from './presenter-notes';
import { scaleForWidth, sizePreviewHost } from './presenter-preview-box';
import type { PresenterViewHandle, PresenterViewOptions } from './presenter-view';

/**
 * The vanilla phone presenter console: the single-column layout React, Vue,
 * Angular and Svelte show on a phone, in place of the split-screen console,
 * whose rail keeps a 260px minimum (on a 412px phone the current slide was
 * about 150px wide).
 *
 * Header, ink tools, the fitted slide, next slide, notes and Prev / Next, laid
 * out (one column, or two in landscape) by the shared `presenter-mobile` helpers.
 *
 * Ink: the slide box is this console's `annotationStage`, so the viewer's one
 * ink layer (the shared `createPresentationInkController` behind
 * `presentation-annotations`, which the split-screen console uses too) mounts
 * on it: the armed pen, highlighter, eraser or laser draws on the phone's own
 * slide and into the presenter session snapshot, and Keep / Discard on exit
 * still sees every stroke.
 *
 * @module viewer/presenter/mobile-presenter-view
 */

/** The phone console's options: the split-screen console's, plus a snapshot patch. */
export interface MobilePresenterViewOptions extends PresenterViewOptions {
	/** Merge a patch into the presenter session snapshot. */
	updateSnapshot: (patch: Partial<PresentationSnapshot>) => void;
}

const REGION_KEYS = [
	'display',
	'gridTemplateColumns',
	'gridTemplateRows',
	'gridTemplateAreas',
	'gridArea',
	'minWidth',
	'minHeight',
	'overflow',
	'padding',
] as const satisfies ReadonlyArray<keyof MobilePresenterRegionStyle>;

/** Apply a region's layout style, clearing what the previous orientation set. */
function applyRegion(element: HTMLElement, style: MobilePresenterRegionStyle): void {
	for (const key of REGION_KEYS) {
		element.style[key] = style[key] ?? '';
	}
}

function region(doc: Document, className: string, tag = 'div'): HTMLElement {
	const element = doc.createElement(tag);
	element.className = className;
	return element;
}

function heading(doc: Document, text: string): HTMLElement {
	const element = region(doc, 'pptxv-presenter-heading');
	element.textContent = text;
	return element;
}

export function mountMobilePresenterView(options: MobilePresenterViewOptions): PresenterViewHandle {
	registerPptxWebControls();
	const { doc, t } = options;
	const root = region(doc, 'pptxv-mpresenter');
	root.setAttribute('role', 'region');
	root.setAttribute('aria-label', t('pptx.presenter.presenterView'));
	// The shared slide navigator (See All Slides, Ctrl+S) reads its metrics here.
	for (const [name, value] of Object.entries(presenterConsoleCssVars())) {
		root.style.setProperty(name, value);
	}

	const header = region(doc, 'pptxv-mpresenter-header');
	const timer = region(doc, 'pptxv-mpresenter-timer');
	const elapsed = region(doc, 'pptxv-mpresenter-elapsed');
	timer.append(heading(doc, t('pptx.presenter.elapsed')), elapsed);
	const counter = region(doc, 'pptxv-mpresenter-counter', 'span');
	const exit = doc.createElement('button');
	exit.type = 'button';
	exit.className = 'pptxv-mpresenter-exit';
	exit.setAttribute('aria-label', t('pptx.presenter.endPresentation'));
	exit.title = t('pptx.presenter.endPresentation');
	exit.textContent = '\u2715';
	exit.addEventListener('click', () => options.end());
	header.append(timer, counter, exit);

	// The desktop strip, limited to its ink tools (pressed = the armed tool).
	const tools = doc.createElement('pptx-ui-presenter-console') as PptxUiPresenterConsoleElement;
	tools.className = 'pptxv-mpresenter-tools';
	tools.addEventListener('presenter-console-request', (event) => {
		const patch = mobilePresenterInkRequest(
			(event as PresenterConsoleRequestEvent).detail.id,
			options.getSnapshot(),
		);
		if (patch) {
			options.updateSnapshot(patch);
		}
	});

	const main = region(doc, 'pptxv-mpresenter-main');
	main.dataset.pptxMpresenterMain = 'true';
	const stage = region(doc, 'pptxv-mpresenter-stage');
	stage.dataset.pptxPresenterSlide = 'true';
	// The slide is drawn in its own child so a refit never removes the ink layer
	// mounted beside it in the stage.
	const slideHost = region(doc, 'pptxv-mpresenter-slide');
	stage.append(slideHost);
	main.append(stage);

	const nextRow = region(doc, 'pptxv-mpresenter-next');
	const thumb = region(doc, 'pptxv-mpresenter-thumb');
	nextRow.append(heading(doc, t('pptx.presenter.nextSlidePreview')), thumb);

	const notes = region(doc, 'pptxv-mpresenter-notes');
	const notesBody = region(doc, 'pptxv-mpresenter-notes-body');
	notes.append(heading(doc, t('pptx.presenter.speakerNotes')), notesBody);

	const controls = region(doc, 'pptxv-mpresenter-ctl');
	const navButton = (id: 'prev' | 'next'): HTMLButtonElement => {
		const button = doc.createElement('button');
		button.type = 'button';
		button.dataset.pptxPresenterControl = id;
		const label = t(id === 'prev' ? 'pptx.presenter.previousSlide' : 'pptx.presenter.nextSlide');
		button.setAttribute('aria-label', label);
		button.title = label;
		const text = doc.createElement('span');
		text.textContent = t(id === 'prev' ? 'pptx.presenter.prev' : 'pptx.presenter.next');
		const icon = createIcon(doc, id === 'prev' ? 'chevron-left' : 'chevron-right');
		button.append(...(id === 'prev' ? [icon, text] : [text, icon]));
		button.addEventListener('click', () => options.move(id === 'prev' ? -1 : 1));
		return button;
	};
	const prev = navButton('prev');
	const next = navButton('next');
	controls.append(prev, next);

	root.append(header, tools, main, nextRow, notes, controls);
	options.container.append(root);

	let host: ViewportClientSize = { width: 0, height: 0 };
	let pane: ViewportClientSize = { width: 0, height: 0 };
	let painted = false;

	/** Lay the console out for its measured size and draw the slide at the fit. */
	function syncLayout(): void {
		const canvas = options.canvasSize();
		const layout = mobilePresenterLayout(canvas, host, pane);
		root.dataset.pptxMpresenterOrientation = layout.orientation;
		applyRegion(root, layout.root);
		applyRegion(header, layout.header);
		applyRegion(tools, layout.tools);
		applyRegion(main, layout.main);
		applyRegion(nextRow, layout.next);
		applyRegion(notes, layout.notes);
		applyRegion(controls, layout.controls);
		stage.style.width = `${String(layout.slide.width)}px`;
		stage.style.height = `${String(layout.slide.height)}px`;
		disposePptxRenderStage(slideHost);
		slideHost.replaceChildren();
		const slide = options.getSlides()[options.getCurrent()];
		if (slide) {
			slideHost.append(options.renderSlide(slide, layout.slide.scale));
			sizePreviewHost(slideHost, canvas, layout.slide.scale);
		} else {
			const empty = region(doc, 'pptxv-presenter-empty');
			empty.textContent = t(PRESENTER_RAIL_LABEL_KEYS.noSlides);
			slideHost.append(empty);
		}
	}

	/** Repaint everything that depends on which slide is current. */
	function syncSlide(): void {
		const slides = options.getSlides();
		const current = options.getCurrent();
		syncLayout();
		counter.textContent = mobileSlideCounter(current, slides.length);
		prev.disabled = presenterPrevDisabled(current);
		// Never disabled: the last slide advances to the end-of-show screen.
		next.disabled = presenterNextDisabled();
		disposePptxRenderStage(thumb);
		thumb.replaceChildren();
		const upcoming = nextPresentedSlide(
			slides,
			current,
			options.getActiveCustomShow?.(),
			options.getAuthoredRange?.(),
		);
		if (upcoming) {
			const canvas = options.canvasSize();
			const size = mobileNextThumbSize(canvas.width, canvas.height);
			thumb.append(options.renderSlide(upcoming, size.scale));
			sizePreviewHost(thumb, canvas, size.scale);
		} else {
			thumb.style.removeProperty('width');
			thumb.style.removeProperty('height');
			const end = doc.createElement('em');
			end.className = 'pptxv-presenter-empty';
			end.textContent = t('pptx.presenter.endOfPresentation');
			thumb.append(end);
		}
		paintPresenterNotes(doc, t, notesBody, slides[current]);
	}

	let navigator: HTMLElement | null = null;
	function closeNavigator(): void {
		if (navigator) {
			disposePptxRenderStage(navigator);
		}
		navigator?.remove();
		navigator = null;
	}
	function openNavigator(): void {
		closeNavigator();
		navigator = buildPresenterNavigator({
			doc,
			t,
			slides: options.getSlides(),
			current: options.getCurrent(),
			renderSlide: options.renderSlide,
			tileScale: scaleForWidth(options.canvasSize(), PRESENTER_LAYOUT_METRICS.navigatorTileWidth),
			canvas: options.canvasSize(),
			select: (index) => {
				options.navigate(index);
				closeNavigator();
			},
			close: () => closeNavigator(),
		});
		root.append(navigator);
	}

	function syncSnapshot(): void {
		tools.state = { ...mobilePresenterInkViewState(options.getSnapshot()), translate: t };
	}

	function syncClock(): void {
		elapsed.textContent = formatMobileElapsed(options.getElapsedMs());
	}

	const stopHost = observeViewportClientSize(root, (size) => {
		host = size;
		if (painted) {
			syncLayout();
		}
	});
	const stopPane = observeViewportClientSize(main, (size) => {
		pane = size;
		if (painted) {
			syncLayout();
		}
	});
	syncSlide();
	painted = true;
	syncSnapshot();
	syncClock();
	const clockTimer = setInterval(syncClock, 1000);

	return {
		annotationStage: stage,
		syncSlide,
		syncSnapshot,
		// See All Slides (Ctrl+S) raises the split-screen console's navigator.
		showAllSlides: () => openNavigator(),
		dispose: () => {
			stopHost();
			stopPane();
			clearInterval(clockTimer);
			closeNavigator();
			disposePptxRenderStage(root);
			root.remove();
		},
	};
}
