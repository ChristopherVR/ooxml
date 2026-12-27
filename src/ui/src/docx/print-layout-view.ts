import { onFontSetChange } from '../fonts/font-set-events';
import type { DocumentModel } from 'ooxml-core/docx';
import { displayedPageColor, themedPageBorders } from 'ooxml-core/docx/ui';
import {
	listRevisions,
	loadWordHyphenation,
	reviewDocumentFormatting,
	reviewFormattingWarnings,
	type ReviewDisplayMode,
} from 'ooxml-core/docx';
import {
	createLayoutSession,
	finalReviewStructure,
	printBlockPages,
	type LayoutResult,
	type LayoutReviewOptions,
} from 'ooxml-core/docx/layout';
import { createCanvasMeasurer } from './canvas-measurer';
import { pictures3dLoading, preloadPictures3d } from './picture-frame';
import { applyPrintPageFill } from './print-page-fill';
import {
	renderPrintLayout,
	type PictureUrl,
	type PrintLayoutHandle,
	type PrintLayoutOptions,
} from './print-layout';
import { createPageDecorator } from './print-header-footer';
import { suppressedLineNumberParagraphs } from './print-line-numbers';
import type { PrintedPageLookup } from './ruler-sync';
import { printedRulerPage } from './ruler-page';

const RELAYOUT_DELAY_MS = 32;

type PrintDrawing =
	| { blockId: string; kind: 'float'; index: number }
	| { blockId: string; kind: 'inline'; offset: number };

/** Paginated document projection, with native editing supplied by the ProseMirror input bridge. */
export interface PrintLayoutController {
	/** Mount this in the DOM alongside the continuous editing surface. */
	element: HTMLElement;
	setActive(active: boolean): void;
	resolveClick(target: Element, clientX: number): { blockId: string; offset: number } | null;
	scheduleRelayout(model: DocumentModel): void;
	/** Clears the previous document and any pending layouts before a document swap. */
	reset(): void;
	/** Lays out now, dropping a pending debounced layout. */
	relayoutNow(model: DocumentModel): void;
	/** Lays out what still waits for its turn, for a key that goes by the lines on the page. */
	settle(): void;
	/** Measures again from scratch, as when a web font arrives (also after its stylesheet left). */
	remeasure(): void;
	/** Recomputes which page is most visible; call on the scroll container's `scroll` event. */
	refreshCurrentPage(force?: boolean): void;
	pageStatus(): { current: number; total: number } | null;
	/** The laid-out page sheets currently in the DOM, in order. */
	pageElements(): HTMLElement[];
	pageSnapshot(index: number): HTMLElement | undefined;
	ensureBlock(id: string, offset: number): void;
	/** The page that holds a paragraph, or the page whose header, footer or note is being edited. */
	pageOf: PrintedPageLookup;
	revealDrawing(drawing: PrintDrawing): void;
	/** Increments on every layout pass so dependants (the page navigator) know when to rebuild. */
	layoutVersion(): number;
	/** Scrolls the given 1-based page to the top of the scroll container. */
	scrollToPage(page: number): void;
	/** Approximations collected by the last layout pass (see `LayoutResult.approximations`). */
	approximations(): string[];
	/** Starts following print and font events; fonts that arrived while away are measured afresh. */
	connect(): void;
	/** Stops following them and drops any pending layout, so nothing global holds the editor. */
	disconnect(): void;
	/** Lays out immediately (no debounce) and opens the browser print dialog for the paginated render. */
	print(model: DocumentModel, note: (message: string) => void): void;
	/**
	 * Holds layout while an in-page header, footer or note editor is open (a relayout would replace
	 * the page it lives in); releasing lays out the latest model. `page` (a zero-based index) stays
	 * mounted while held, so scrolling a long document does not tear the open editor down.
	 */
	holdLayout(held: boolean, page?: number): void;
}

export function createPrintLayoutController(
	scrollContainer: HTMLElement,
	onRequestCursor: (blockId: string, offset: number) => void,
	pictureUrl?: PictureUrl,
	onLayout?: () => void,
	getReviewMode: () => ReviewDisplayMode = () => 'all',
	isEditing: () => boolean = () => false,
	getFieldOptions: () => Pick<
		LayoutReviewOptions,
		'fieldCodes' | 'pageReferenceLanguage' | 'clockDefaults'
	> = () => ({}),
): PrintLayoutController {
	let measurer = createCanvasMeasurer();
	let session = createLayoutSession(measurer, { incremental: true });
	let lastModel: DocumentModel | null = null;
	// Widths measured before a web font loads come from a fallback font; measure again once it has,
	// and when host fonts (`fonts`) are added or removed, which fire no `loadingdone`.
	const fonts = typeof document === 'undefined' ? undefined : document.fonts;
	let stopFontWatch: (() => void) | undefined;
	const onFontsLoaded = () => {
		measurer = createCanvasMeasurer();
		session = createLayoutSession(measurer, { incremental: true });
		const model = pendingModel ?? lastModel;
		if (model && !element.hidden) {
			if (timer) clearTimeout(timer);
			timer = undefined;
			pendingModel = null;
			relayout(model);
		}
	};
	const element = document.createElement('div');
	element.className = 'dve-print-pages';
	element.hidden = true;

	let handle: PrintLayoutHandle | null = null;
	let result: LayoutResult | null = null;
	let currentPage = 1;
	let version = 0;
	let timer: ReturnType<typeof setTimeout> | undefined;
	let pendingModel: DocumentModel | null = null;
	let projectionWarnings: string[] = [];
	let pageSheets: HTMLElement[] = [];
	let pageForBlock: ReturnType<typeof printBlockPages> | undefined;
	let pinnedPage: number | undefined;
	let editorPage: number | undefined;
	/** The print request waiting for its pictures; a later one, or another document, replaces it. */
	let printing: object | undefined;
	let snapshotsWait = false;
	const pins = () => [pinnedPage, editorPage];
	const beforePrint = () => {
		if (element.isConnected && !element.hidden) handle?.renderAll();
	};
	const afterPrint = () => {
		if (element.isConnected && !element.hidden) handle?.showPages(currentPage - 1, pins());
	};
	let connection: 'new' | 'connected' | 'disconnected' = 'new';

	let held = false;
	let heldModel: DocumentModel | null = null;
	let englishHyphenation: LayoutReviewOptions['englishHyphenation'];
	let dictionaryLoad: ReturnType<typeof loadWordHyphenation>;
	let plainPageContext:
		| {
				sections: DocumentModel['sections'];
				storySettings: readonly (boolean | number | undefined)[];
				measurer: typeof measurer;
				mode: ReviewDisplayMode;
		  }
		| undefined;
	function relayout(model: DocumentModel) {
		if (held) {
			heldModel = model;
			return;
		}
		if (!lastModel) preloadPictures3d([model.sections, model.footnotes, model.endnotes]);
		lastModel = model;
		const requested = loadWordHyphenation(model);
		if (requested && !englishHyphenation && requested !== dictionaryLoad) {
			dictionaryLoad = requested;
			void requested.then((dictionary) => {
				englishHyphenation = dictionary;
				if (
					dictionary &&
					lastModel &&
					!pendingModel &&
					!element.hidden &&
					connection !== 'disconnected'
				)
					relayout(lastModel);
			});
		}
		const dictionary = requested && englishHyphenation;
		const mode = getReviewMode();
		const joined = new Set<string>();
		if (mode === 'final') model = finalReviewStructure(model, (id) => joined.add(id));
		const projected = reviewDocumentFormatting(model, mode);
		model = projected.model;
		const { fieldCodes, ...fieldOptions } = getFieldOptions();
		const now = new Date();
		const storyOptions = {
			...fieldOptions,
			...(dictionary && { englishHyphenation: dictionary }),
		};
		result = session.layoutDocumentModel(model, {
			now,
			reviewDisplayMode: mode,
			reviewProjected: true,
			refreshPageReferences: true,
			...storyOptions,
			...(fieldCodes && { fieldCodes }),
		});
		projectionWarnings = reviewFormattingWarnings(projected.diagnostics);
		if (
			(mode === 'simple' || mode === 'original') &&
			listRevisions(model).some(
				(revision) => revision.runIndex === undefined && revision.kind !== 'paragraphChange',
			)
		)
			projectionWarnings.push(
				'Print Layout retains revised paragraph marks; merging them for review display is not yet supported.',
			);
		result.approximations = [...new Set([...result.approximations, ...projectionWarnings])];
		const pages = result.pages;
		pageForBlock = printBlockPages(result);
		pinnedPage = undefined;
		const simpleDecorations =
			joined.size === 0 &&
			(model.sections?.length ?? 0) <= 1 &&
			!model.sections?.some(
				(section) =>
					section.headers || section.footers || section.pageBorders || section.lineNumberSettings,
			);
		const section = model.sections?.[0];
		const storySettings = [
			model.evenAndOddHeaders,
			section?.titlePage,
			section?.pageNumbering?.start,
			section?.headerDistanceTwips,
			section?.footerDistanceTwips,
		];
		const reusePlainPages =
			simpleDecorations &&
			plainPageContext?.measurer === measurer &&
			plainPageContext.mode === mode &&
			plainPageContext.sections === model.sections &&
			storySettings.every((value, index) => value === plainPageContext?.storySettings[index]);
		plainPageContext = simpleDecorations
			? { sections: model.sections, storySettings, measurer, mode }
			: undefined;
		const options: PrintLayoutOptions = {
			virtual: pages.length > 10,
			deferInitialShow: pages.length > 10,
			reusePlainPages,
			model,
			measurer,
			readOnlyParagraphs: joined,
			onPageRender: createPageDecorator(
				model,
				pages,
				now,
				pictureUrl,
				mode,
				measurer,
				storyOptions,
			),
			lineNumbers: (model.sections ?? []).map((section) =>
				section.lineNumberSettings && section.rightToLeft
					? { ...section.lineNumberSettings, rightToLeft: true }
					: section.lineNumberSettings,
			),
			pageBorders: (model.sections ?? []).map((section) =>
				themedPageBorders(section.pageBorders, model.theme),
			),
			suppressedLineNumberParagraphs: suppressedLineNumberParagraphs(model),
		};
		if (handle) handle.update(result, options);
		else {
			handle = renderPrintLayout(result, pictureUrl, options);
			// Selection and drawing overlays stay mounted when a document is replaced.
			element.prepend(handle.element);
		}
		const pageColor = displayedPageColor(model);
		if (pageColor) handle.element.style.setProperty('--dve-page-color', `#${pageColor}`);
		else handle.element.style.removeProperty('--dve-page-color');
		applyPrintPageFill(handle.element, model, pictureUrl);
		pageSheets = [...handle.element.querySelectorAll<HTMLElement>('.dve-print-page')];
		version++;
		pagePositionDirty = true;
		refreshCurrentPage(true);
		onLayout?.();
	}

	function settle() {
		clearTimeout(timer);
		timer = undefined;
		const latest = pendingModel;
		pendingModel = null;
		if (latest) relayout(latest);
	}

	function onClick(event: MouseEvent) {
		if (isEditing() || !handle || !(event.target instanceof Element)) return;
		const hit = handle.resolveClick(event.target, event.clientX);
		if (hit) onRequestCursor(hit.blockId, hit.offset);
	}
	element.addEventListener('click', onClick);

	let pagePositionDirty = true;
	const markPagePositionDirty = () => {
		pagePositionDirty = true;
	};

	function refreshCurrentPage(force = true) {
		const pages = pageSheets;
		if (!pages.length) {
			currentPage = 1;
			pagePositionDirty = false;
			return;
		}
		if (!force && !pagePositionDirty) return;
		pagePositionDirty = false;
		const anchor = scrollContainer.getBoundingClientRect().top + scrollContainer.clientHeight / 3;
		// Page sheets are ordered vertically, including documents with mixed page sizes.
		let low = 0;
		let high = pages.length;
		while (low < high) {
			const mid = (low + high) >>> 1;
			if (pages[mid]!.getBoundingClientRect().top < anchor) low = mid + 1;
			else high = mid;
		}
		const after = Math.min(low, pages.length - 1);
		const before = Math.max(0, after - 1);
		currentPage =
			(Math.abs(pages[before]!.getBoundingClientRect().top - anchor) <=
			Math.abs(pages[after]!.getBoundingClientRect().top - anchor)
				? before
				: after) + 1;
		handle?.showPages(currentPage - 1, pins());
	}

	return {
		element,
		resolveClick: (target, clientX) => handle?.resolveClick(target, clientX) ?? null,
		setActive(active) {
			element.hidden = !active;
			if (active) {
				pagePositionDirty = true;
			} else {
				if (timer) clearTimeout(timer);
				timer = undefined;
				pendingModel = null;
			}
		},
		remeasure: onFontsLoaded,
		reset() {
			if (timer) clearTimeout(timer);
			timer = undefined;
			pendingModel = null;
			lastModel = null;
			printing = undefined;
			heldModel = null;
			held = false;
			editorPage = undefined;
			pinnedPage = undefined;
			result = null;
			pageSheets = [];
			pageForBlock = undefined;
			currentPage = 1;
			pagePositionDirty = true;
			projectionWarnings = [];
			plainPageContext = undefined;
			session = createLayoutSession(measurer, { incremental: true });
			handle?.dispose();
			handle = null;
		},
		relayoutNow(model) {
			if (timer) clearTimeout(timer);
			timer = undefined;
			pendingModel = null;
			relayout(model);
		},
		scheduleRelayout(model) {
			pendingModel = model;
			if (timer !== undefined) return;
			// Keep displaying input during continuous typing instead of waiting for a typing pause.
			timer = setTimeout(settle, RELAYOUT_DELAY_MS);
		},
		settle,
		holdLayout(value, page) {
			held = value;
			editorPage = value ? page : undefined;
			// An edit still waiting for its turn is the newest: the next story may hold the pages again
			// before that comes.
			const latest = pendingModel ?? heldModel ?? lastModel;
			heldModel = null;
			if (value || !latest || element.hidden) return;
			if (timer) clearTimeout(timer);
			timer = undefined;
			pendingModel = null;
			relayout(latest);
		},
		refreshCurrentPage,
		pageStatus() {
			return result ? { current: currentPage, total: result.pages.length } : null;
		},
		pageElements: () => [...pageSheets],
		pageSnapshot(index) {
			const sheet = handle?.pageSnapshot(index);
			const loading = snapshotsWait ? undefined : pictures3dLoading();
			if (loading) {
				// The copy keeps its 3-D pictures flat: have the pages copied again once they can be drawn.
				snapshotsWait = true;
				void loading.then((loaded) => {
					snapshotsWait = false;
					if (!loaded || !handle || connection === 'disconnected') return;
					version++;
					onLayout?.();
				});
			}
			return sheet;
		},
		ensureBlock(id, offset) {
			pinnedPage = pageForBlock?.(id, offset);
			handle?.showPages(currentPage - 1, pins());
		},
		pageOf(id, offset, section) {
			const index =
				editorPage ?? (id === undefined ? 0 : (pageForBlock?.(id, offset) ?? pageForBlock?.(id)));
			const page = index === undefined ? undefined : result?.pages[index];
			const element = index === undefined ? undefined : pageSheets[index];
			return page && element && { element, ...printedRulerPage(page, section) };
		},
		revealDrawing(drawing) {
			const { blockId } = drawing;
			const page =
				drawing.kind === 'float'
					? result?.pages.findIndex((sheet) =>
							sheet.floats?.some(
								(float) => float.blockId === blockId && float.index === drawing.index,
							),
						)
					: pageForBlock?.(blockId, drawing.offset);
			if (page === undefined || page < 0) return;
			handle?.showPages(currentPage - 1, [...pins(), page]);
			const block = `[data-block-id="${CSS.escape(blockId)}"]`;
			const selector =
				drawing.kind === 'float'
					? `.dve-print-float${block}[data-float-index="${drawing.index}"]`
					: `.dve-print-line${block} .dve-print-picture[data-source-start="${drawing.offset}"]`;
			pageSheets[page]
				?.querySelector(selector)
				?.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
		},
		layoutVersion: () => version,
		scrollToPage(page) {
			const target = pageSheets[page - 1];
			if (!target) return;
			currentPage = page;
			handle?.showPages(page - 1, pins());
			target.scrollIntoView?.({ block: 'start' });
		},
		approximations() {
			return result?.approximations ?? [];
		},
		print(model, note) {
			if (timer) clearTimeout(timer);
			timer = undefined;
			pendingModel = null;
			relayout(model);
			for (const warning of projectionWarnings) note(warning);
			handle?.renderAll();
			const printPages = () => {
				// Outside Print Layout this container is hidden and the print stylesheet hides the draft
				// surface, so it is shown for the duration of window.print() and hidden again after.
				const wasHidden = element.hidden;
				element.hidden = false;
				try {
					printLayoutResult(result, note);
				} finally {
					element.hidden = wasHidden;
					handle?.showPages(currentPage - 1, pins());
				}
			};
			const request = (printing = {});
			const loading = pictures3dLoading();
			if (!loading) return printPages();
			// A page drawn just now has its 3-D pictures flat until their drawing code is there.
			void loading.then(() => {
				if (printing !== request) return;
				handle?.renderAll();
				printPages();
			});
		},
		connect() {
			if (connection === 'connected') return;
			if (connection === 'disconnected') {
				measurer = createCanvasMeasurer();
				session = createLayoutSession(measurer, { incremental: true });
			}
			connection = 'connected';
			stopFontWatch = onFontSetChange(fonts, onFontsLoaded);
			scrollContainer.addEventListener('scroll', markPagePositionDirty, { passive: true });
			window.addEventListener('resize', markPagePositionDirty, { passive: true });
			window.addEventListener('beforeprint', beforePrint);
			window.addEventListener('afterprint', afterPrint);
		},
		disconnect() {
			if (connection !== 'connected') return;
			connection = 'disconnected';
			printing = undefined;
			if (timer) clearTimeout(timer);
			timer = undefined;
			pendingModel = null;
			stopFontWatch?.();
			stopFontWatch = undefined;
			scrollContainer.removeEventListener('scroll', markPagePositionDirty);
			window.removeEventListener('resize', markPagePositionDirty);
			window.removeEventListener('beforeprint', beforePrint);
			window.removeEventListener('afterprint', afterPrint);
		},
	};
}

/** `@page`-sized print path: prints the current Print Layout render as-is. */
export function printLayoutResult(
	result: LayoutResult | null,
	note: (message: string) => void,
): void {
	const first = result?.pages[0];
	if (!result || !first) return;
	if (
		result.pages.some((page) => page.widthPx !== first.widthPx || page.heightPx !== first.heightPx)
	)
		note(
			'Printing uses the first page’s size for @page; mixed page sizes across sections print at one size.',
		);
	const style = document.createElement('style');
	style.textContent = `@page { size: ${first.widthPx / 96}in ${first.heightPx / 96}in; margin: 0; }`;
	document.head.append(style);
	window.print();
	style.remove();
}
