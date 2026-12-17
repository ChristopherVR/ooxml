import type { EditorCore } from './editor-core';
import { documentWordCount } from 'ooxml-core/docx/ui';
import { formatPageStatus, formatWordCount, translate } from './localization';
import { ZOOM_MAX, ZOOM_MIN } from './status-bar';
import { DOCUMENT_VIEWS, isDocumentView, type DocumentView } from './document-views';

const ZOOM_STEP = 10;
const clamp = (value: number, low: number, high: number) => Math.min(Math.max(value, low), high);

/** Print Layout's current page and page count, or null outside Print Layout (no pages). */
export function wordPageStatus(core: EditorCore): { current: number; total: number } | null {
	return core.pages.viewMode === 'print' ? (core.shell.printLayout?.pageStatus() ?? null) : null;
}

/** Scrolls Print Layout to `target` (clamped to the pages); false outside Print Layout. */
export function goToWordPage(core: EditorCore, target: number): boolean {
	const now = wordPageStatus(core);
	if (!now || !Number.isFinite(target)) return false;
	core.shell.printLayout?.scrollToPage(clamp(Math.round(target), 1, now.total));
	core.refreshControls();
	return true;
}

/** The zoom in percent. */
export function wordZoom(core: EditorCore): number {
	return Math.round(core.pages.zoom * 100);
}

/** Zooms to `percent`, clamped to the status bar's range; false for a value that is not a number. */
export function setWordZoom(core: EditorCore, percent: number): boolean {
	if (!Number.isFinite(percent)) return false;
	core.pages.setZoom(clamp(Math.round(percent), ZOOM_MIN, ZOOM_MAX));
	core.refreshControls();
	return true;
}

/** One zoom step (10 percentage points) in or out. */
export function stepWordZoom(core: EditorCore, direction: 1 | -1): boolean {
	return setWordZoom(core, wordZoom(core) + direction * ZOOM_STEP);
}

/**
 * Page navigation state for custom controls. Pages exist only in Print Layout; in Draft the
 * document is one continuous page and `pagesAvailable` is false.
 */
export function wordNavigationProps(core: EditorCore) {
	const status = wordPageStatus(core);
	const page = status?.current ?? 1;
	const pageCount = status?.total ?? 1;
	const live = () => wordPageStatus(core);
	const goTo = (target: number): boolean => goToWordPage(core, target);
	return {
		labels: {
			'Previous page': translate(core.locale, 'Previous page'),
			'Next page': translate(core.locale, 'Next page'),
			'Layout view': translate(core.locale, 'Layout view'),
			...Object.fromEntries(DOCUMENT_VIEWS.map(([, key]) => [key, translate(core.locale, key)])),
		} as Record<string, string>,
		viewMode: core.pages.views.active,
		/** False in Draft, where there are no pages to move between. */
		pagesAvailable: status !== null,
		page,
		pageCount,
		pageText: formatPageStatus(core.locale, page, pageCount),
		canGoPrevious: status !== null && page > 1,
		canGoNext: status !== null && page < pageCount,
		onGoToPage: goTo,
		onPreviousPage: (): boolean => {
			const now = live();
			return Boolean(now && now.current > 1) && goTo((now?.current ?? 1) - 1);
		},
		onNextPage: (): boolean => {
			const now = live();
			return Boolean(now && now.current < now.total) && goTo((now?.current ?? 1) + 1);
		},
		onViewModeChange: (mode: DocumentView): boolean => {
			if (!isDocumentView(mode)) return false;
			core.pages.setViewMode(mode);
			return true;
		},
	};
}
export type WordNavigationProps = ReturnType<typeof wordNavigationProps>;

/** Word count and zoom state for custom status controls. */
export function wordStatusProps(core: EditorCore) {
	const doc = core.view?.state.doc;
	const words = doc ? documentWordCount(doc, core.element.lang || undefined) : 0;
	const zoom = wordZoom(core);
	const setZoom = (percent: number): boolean => setWordZoom(core, percent);
	return {
		labels: { Zoom: translate(core.locale, 'Zoom') } as Record<string, string>,
		words,
		wordText: formatWordCount(core.locale, words),
		zoom,
		minZoom: ZOOM_MIN,
		maxZoom: ZOOM_MAX,
		onZoomChange: setZoom,
		onZoomIn: (): boolean => stepWordZoom(core, 1),
		onZoomOut: (): boolean => stepWordZoom(core, -1),
	};
}
export type WordStatusProps = ReturnType<typeof wordStatusProps>;
