import { ViewModes } from './view-modes';
import type { DocumentView } from './document-views';
import type { DocumentModel, SectionProperties, ThemeColorReference } from 'ooxml-core/docx';
import { closeHistory } from 'prosemirror-history';
import { applyPageSetup, type PageSetupValues } from 'ooxml-core/docx';
import { twips } from 'ooxml-core/units';
import { emit } from './events';
import type { EditorHost } from './editor-host';
import { findLocalizedControl } from './localization';
import type { PrintLayoutController } from './print-layout-view';
import { applyPageStyles } from './ribbon-commands';
import {
	currentSectionIndex,
	insertSectionBreak,
	sectionsOf,
	withSection,
} from './section-commands';
import { currentWatermark, withWatermark, type AnyWatermark } from './watermark-commands';
import {
	enableSlot,
	newHeaderFooterId,
	nextPartName,
	withBlankHeaderFooter,
	withPageNumber,
	withSlot,
} from './header-footer-commands';
import { pageSetupChange } from './page-setup-change';
import { pageSizeOf } from 'ooxml-core/docx';
import { columnPreset } from 'ooxml-core/docx';
import type { RibbonAction } from './ribbon';
import { isSharedDocument, setSections } from 'ooxml-core/docx/ui';
import type { StatusBar } from './status-bar';
import { ZOOM_MAX, ZOOM_MIN } from './status-bar';
import { autoFitZoom, pinchZoom } from './auto-fit';
import { fitZoomPercent, type ZoomFit } from 'ooxml-core/docx/ui';

export interface PageControllerHost extends EditorHost {
	paper(): HTMLElement | undefined;
	toolbar(): HTMLElement | undefined;
	statusBar(): StatusBar | undefined;
	printLayout(): PrintLayoutController | undefined;
	printEditing?(active: boolean): void;
	beforeViewChange?(): void;
	configureRibbon?(): void;
	refreshEditable?(): void;
	refreshControls(): void;
	/** The pages were drawn at another zoom. */
	zoomed?(): void;
	/** The author tracked changes are recorded under (Outline's tracked moves). */
	reviewAuthor?(): string;
	/** True while a collaboration session shares the body. */
	collaborating?(): boolean;
	/** `customization.forceTrackChanges`: Outline moves are tracked whatever the document says. */
	forcesTracking?(): boolean;
	/** The collaboration room's id generator, so new revisions and paragraphs never collide. */
	revisionIds?(): ((kind: string) => string) | undefined;
}

/** Page setup, section breaks, zoom, Web/Print Layout and printing. */
export class PageController {
	zoom = 1;
	readonly views: ViewModes;

	get viewMode() {
		return this.views.mode;
	}
	/** True once the user picked a zoom; the automatic fit to a narrow viewport then stays out. */
	private userZoomed = false;
	private observed?: HTMLElement;

	/** What the lazily loaded header and footer designs build on (so they share these modules). */
	readonly tools = {
		enableSlot,
		newHeaderFooterId,
		nextPartName,
		withSlot,
		sectionsOf,
		currentSectionIndex,
	};

	constructor(private readonly host: PageControllerHost) {
		this.views = new ViewModes(host);
	}

	/** Page setup applies to the section holding the selection, as in Word, and is undoable. */
	changePageSetup(key: Extract<RibbonAction, { type: 'page' }>['key'], value: string): void {
		const view = this.host.view();
		if (!view?.editable || !this.host.canEditOutsideBody()) return;
		const model = this.host.model();
		const index = currentSectionIndex(view, model);
		const section = sectionsOf(model)[index];
		if (!section) return;
		const next = pageSetupChange(model, index, section, key, value);
		this.dispatchSections(next);
	}

	/** Shows the selection's section settings in the Layout tab. */
	syncControls(): void {
		const view = this.host.view();
		const toolbar = this.host.toolbar();
		if (!view || !toolbar) return;
		const model = this.host.model();
		const section = sectionsOf(model)[currentSectionIndex(view, model)];
		if (!section) return;
		const setSelect = (label: string, value: string) => {
			const select = findLocalizedControl<HTMLSelectElement>(toolbar, label);
			if (select) select.value = value;
		};
		setSelect('Orientation', section.orientation);
		setSelect('Hyphenation', model.autoHyphenation ? 'auto' : 'none');
		setSelect('Page size', pageSizeOf(section) ?? '');
		setSelect('Vertical alignment', section.verticalAlign ?? 'top');
		for (const button of toolbar.querySelectorAll(
			'[data-localearialabel="Different odd and even pages"]',
		))
			button.setAttribute('aria-pressed', String(Boolean(model.evenAndOddHeaders)));
		setSelect('Columns', columnPreset(section.columns));
		setSelect(
			'Line numbers',
			section.lineNumberSettings ? section.lineNumberSettings.restart : 'none',
		);
		setSelect('Page number format', section.pageNumbering?.format ?? 'decimal');
		setSelect(
			'Page numbering',
			section.pageNumbering?.start !== undefined ? 'restart' : 'continue',
		);
		for (const button of toolbar.querySelectorAll('[data-localearialabel="Different first page"]'))
			button.setAttribute('aria-pressed', String(Boolean(section.titlePage)));
	}

	/** The section holding the selection, for the Page Setup dialog. */
	currentSection(): SectionProperties | undefined {
		const view = this.host.view();
		const model = this.host.model();
		return view ? sectionsOf(model)[currentSectionIndex(view, model)] : undefined;
	}

	/** Applies the Page Setup dialog to the current section as one undoable step. */
	applyPageSetupValues(values: PageSetupValues): void {
		const view = this.host.view();
		if (!view?.editable || !this.host.canEditOutsideBody()) return;
		const model = this.host.model();
		this.dispatchSections(applyPageSetup(model, currentSectionIndex(view, model), values));
	}

	/** Applies ruler margin drags to the current section as one undoable step. */
	applyMargins(margins: {
		leftInches?: number;
		rightInches?: number;
		topInches?: number;
		bottomInches?: number;
	}): void {
		const view = this.host.view();
		if (!view?.editable || !this.host.canEditOutsideBody()) return;
		const model = this.host.model();
		this.dispatchSections(
			withSection(model, currentSectionIndex(view, model), (section) => ({
				...section,
				...(margins.leftInches !== undefined && {
					marginLeftTwips: twips(Math.round(margins.leftInches * 1440)),
				}),
				...(margins.rightInches !== undefined && {
					marginRightTwips: twips(Math.round(margins.rightInches * 1440)),
				}),
				...(margins.topInches !== undefined && {
					marginTopTwips: twips(Math.round(margins.topInches * 1440)),
				}),
				...(margins.bottomInches !== undefined && {
					marginBottomTwips: twips(Math.round(margins.bottomInches * 1440)),
				}),
			})),
		);
	}

	/** Layout > More Columns, recorded as one undoable section edit. */
	applyColumns(columns: SectionProperties['columns'], footnoteColumns?: number): void {
		const view = this.host.view();
		if (!view?.editable || !this.host.canEditOutsideBody()) return;
		const model = this.host.model();
		this.dispatchSections(
			withSection(model, currentSectionIndex(view, model), (section) => ({
				...section,
				columns,
				...(footnoteColumns === undefined ? {} : { footnoteColumns }),
			})),
		);
	}

	/** Layout > Line Numbers options, recorded as one undoable section edit. */
	applyLineNumberSettings(settings: SectionProperties['lineNumberSettings']): void {
		const view = this.host.view();
		if (!view?.editable || !this.host.canEditOutsideBody()) return;
		const model = this.host.model();
		this.dispatchSections(
			withSection(model, currentSectionIndex(view, model), (section) => {
				const { lineNumbering: _on, lineNumberSettings: _settings, ...rest } = section;
				return settings ? { ...rest, lineNumbering: true, lineNumberSettings: settings } : rest;
			}),
		);
	}

	/** Design > Watermark: a text or picture watermark in every header (or none), one undoable step. */
	applyWatermark(spec: AnyWatermark | undefined): void {
		this.changeHeaderFooter((model) => withWatermark(model, spec, newHeaderFooterId));
	}

	/** The document's current watermark, for the Watermark dialog. */
	currentWatermark(): AnyWatermark | undefined {
		return currentWatermark(this.host.model());
	}

	/** Layout > Page Borders, recorded as one undoable section edit. */
	applyPageBorders(borders: SectionProperties['pageBorders']): void {
		const view = this.host.view();
		if (!view?.editable || !this.host.canEditOutsideBody()) return;
		const model = this.host.model();
		this.dispatchSections(
			withSection(model, currentSectionIndex(view, model), (section) => {
				const { pageBorders: _previous, ...rest } = section;
				return borders ? { ...rest, pageBorders: borders } : rest;
			}),
		);
	}

	/** Insert > Page Number: a PAGE field in the header or footer, creating the part when needed. */
	insertPageNumber(
		position: 'top' | 'bottom',
		align: 'left' | 'center' | 'right',
		style?: 'plain' | 'pageOfTotal',
		slot: 'default' | 'first' | 'even' = 'default',
	): boolean {
		return this.changeHeaderFooter((model) =>
			withPageNumber(
				model,
				position,
				align,
				newHeaderFooterId,
				this.host.view() ? currentSectionIndex(this.host.view()!, model) : 0,
				style,
				slot,
			),
		);
	}

	/** Insert > Header / Footer: an empty part when the document has none. */
	insertHeaderFooter(
		kind: 'header' | 'footer',
		slot: 'default' | 'first' | 'even' = 'default',
	): boolean {
		return this.changeHeaderFooter((model) =>
			withBlankHeaderFooter(
				model,
				kind === 'header' ? 'headers' : 'footers',
				newHeaderFooterId,
				this.host.view() ? currentSectionIndex(this.host.view()!, model) : 0,
				slot,
			),
		);
	}

	/** Applies a change to the headers and footers of the model; false when it cannot be made. */
	changeHeaderFooter(change: (model: DocumentModel) => DocumentModel): boolean {
		const view = this.host.view();
		if (!view?.editable || !this.host.canEditOutsideBody()) return false;
		const next = change(this.host.model());
		if (next === this.host.model()) return true;
		this.dispatchSections(next);
		return true;
	}

	/**
	 * Design > Page Color (document-wide, undoable): hex with or without `#`, or `none` to clear. A
	 * Theme Colors pick keeps its reference (`w:background/@w:themeColor`), so the page colour
	 * follows a later theme change.
	 */
	setPageColor(value: string, theme?: ThemeColorReference): void {
		const view = this.host.view();
		if (!view?.editable || !this.host.canEditOutsideBody()) return;
		const hex = value.replace(/^#/, '').toUpperCase();
		const color = /^[0-9A-F]{6}$/.test(hex) ? hex : null;
		view.dispatch(
			view.state.tr
				.setDocAttribute('pageColor', color)
				.setDocAttribute('pageColorTheme', color && theme ? theme : null),
		);
	}

	/** Layout > Hyphenation: `auto` sets `w:autoHyphenation`, `none` clears it (document-wide, undoable). */
	setHyphenation(value: string): void {
		const view = this.host.view();
		if (!view?.editable || !this.host.canEditOutsideBody()) return;
		view.dispatch(view.state.tr.setDocAttribute('autoHyphenation', value === 'auto'));
	}

	/** Header & Footer > Different Odd & Even Pages (document-wide, undoable). */
	toggleEvenOddHeaders(): void {
		const view = this.host.view();
		if (!view?.editable || !this.host.canEditOutsideBody()) return;
		view.dispatch(
			view.state.tr.setDocAttribute('evenAndOddHeaders', !view.state.doc.attrs.evenAndOddHeaders),
		);
	}

	insertSectionBreak(kind: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage'): void {
		const view = this.host.view();
		if (!view?.editable || !this.host.canEditOutsideBody()) return;
		try {
			this.dispatchSections(insertSectionBreak(view, this.host.model(), kind));
		} catch (cause) {
			this.host.reportError(cause);
		}
	}

	/** Records page geometry and section layout on the editor document as one undoable step. */
	private dispatchSections(next: DocumentModel, undoable = true): void {
		const view = this.host.view();
		if (!view) return;
		const { page } = next;
		const tr = closeHistory(view.state.tr).setMeta('addToHistory', undoable);
		// Only what changes: a co-author may be changing the rest.
		for (const [name, value] of Object.entries({
			pageWidth: page.width,
			pageHeight: page.height,
			marginTop: page.marginTop,
			marginRight: page.marginRight,
			marginBottom: page.marginBottom,
			marginLeft: page.marginLeft,
			evenAndOddHeaders: Boolean(next.evenAndOddHeaders),
		}))
			if (tr.doc.attrs[name] !== value) tr.setDocAttribute(name, value);
		setSections(tr, next.sections, isSharedDocument(view.state));
		if (tr.docChanged) view.dispatch(tr);
	}

	/** Page size and margins from the model; one multi-column section also shows its columns. */
	refreshPageStyles(): void {
		const paper = this.host.paper();
		if (!paper) return;
		const model = this.host.model();
		this.observeViewport(paper.parentElement);
		applyPageStyles(paper, model, this.zoom);
		const sections = model.sections ?? [];
		const columns = sections.length === 1 ? sections[0]?.columns : undefined;
		const multiple = columns && columns.count > 1;
		paper.style.columnCount = multiple && columns.equalWidth ? String(columns.count) : '';
		paper.style.columnGap = multiple ? `${((columns.spacingTwips ?? 720) / 15) * this.zoom}px` : '';
		paper.style.columnRule = multiple && columns.separator ? '1px solid currentColor' : '';
	}

	/** Zoom to 100%, the page width or a whole page, from the section holding the selection. */
	zoomTo(mode: ZoomFit): void {
		if (mode === 'pages' && this.viewMode !== 'print') this.setViewMode('print');
		const percent = this.measureFit(mode);
		this.setZoom(percent ?? 100, percent !== undefined && mode === 'pages');
	}

	/** Fit the current section in the available viewport, without changing the document view. */
	measureFit(mode: ZoomFit): number | undefined {
		const canvas = this.host.paper()?.parentElement;
		const section = this.currentSection();
		if (!canvas || !section) return undefined;
		const style = getComputedStyle(canvas);
		const pad = (a: string, b: string) => (parseFloat(a) || 0) + (parseFloat(b) || 0);
		return fitZoomPercent(
			mode,
			{
				width: canvas.clientWidth - pad(style.paddingLeft, style.paddingRight),
				height: canvas.clientHeight - pad(style.paddingTop, style.paddingBottom),
			},
			{ width: section.pageWidthTwips / 15, height: section.pageHeightTwips / 15 },
		);
	}

	/** A zoom the user chose (slider, ribbon, dialog, pinch); it ends the automatic fit. */
	setZoom(percent: number, sideBySide = false): void {
		this.userZoomed = true;
		this.applyZoom(percent, sideBySide);
	}

	/**
	 * Fits the page to the canvas width while the user has not chosen a zoom, so a phone or a narrow
	 * window shows the whole page width (as Word for the web and mobile do) and the zoom returns to
	 * 100% when the window grows. Runs on resize and orientation change.
	 */
	autoFit(): void {
		if (this.userZoomed || this.viewMode === 'web' || this.viewMode === 'read') return;
		const canvas = this.host.paper()?.parentElement;
		if (!canvas || canvas.hasAttribute('data-multipage')) return;
		const style = getComputedStyle(canvas);
		const available =
			canvas.clientWidth -
			(parseFloat(style.paddingLeft) || 0) -
			(parseFloat(style.paddingRight) || 0);
		const percent = autoFitZoom(available, this.host.model().page.width);
		if (percent !== undefined && Math.round(this.zoom * 100) !== percent) this.applyZoom(percent);
	}

	private observeViewport(canvas: HTMLElement | null): void {
		if (!canvas || this.observed === canvas) return;
		this.observed = canvas;
		this.watchPinch(canvas);
		if (typeof ResizeObserver === 'undefined') return;
		let width = canvas.clientWidth;
		new ResizeObserver(() => {
			if (canvas.clientWidth === width) return;
			width = canvas.clientWidth;
			this.autoFit();
		}).observe(canvas);
		queueMicrotask(() => this.autoFit());
	}

	/** Two-finger pinch over the canvas zooms the page; one finger keeps scrolling. */
	private watchPinch(canvas: HTMLElement): void {
		let start: { distance: number; percent: number } | undefined;
		const distance = (e: TouchEvent) => {
			const [a, b] = [e.touches[0], e.touches[1]];
			return a && b ? Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY) : 0;
		};
		canvas.addEventListener(
			'touchstart',
			(e) => {
				start =
					e.touches.length === 2
						? { distance: distance(e), percent: Math.round(this.zoom * 100) }
						: undefined;
			},
			{ passive: true },
		);
		canvas.addEventListener(
			'touchmove',
			(e) => {
				if (!start || e.touches.length !== 2 || start.distance <= 0) return;
				if (e.cancelable) e.preventDefault();
				this.setZoom(pinchZoom(start.percent, distance(e) / start.distance, ZOOM_MIN, ZOOM_MAX));
			},
			{ passive: false },
		);
		canvas.addEventListener('touchend', () => (start = undefined), { passive: true });
	}

	/** `sideBySide` lays Print Layout's pages out two across (View > Multiple Pages). */
	private applyZoom(percent: number, sideBySide = false): void {
		const before = Math.round(this.zoom * 100);
		this.zoom = percent / 100;
		this.host.paper()?.parentElement?.toggleAttribute('data-multipage', sideBySide);
		this.refreshPageStyles();
		this.host.zoomed?.();
		const toolbar = this.host.toolbar();
		const select = toolbar && findLocalizedControl<HTMLSelectElement>(toolbar, 'Zoom');
		if (select && [...select.options].some((option) => option.value === String(percent)))
			select.value = String(percent);
		this.host.statusBar()?.setZoom(percent);
		if (Math.round(percent) !== before) emit(this.host.element, 'zoom-change', Math.round(percent));
	}

	setViewMode(mode: DocumentView): void {
		this.views.select(mode);
	}

	/** Re-lays out Print Layout after a model change (coalesced unless `immediate`, for a swapped document). */
	relayout(immediate = false): void {
		if (this.viewMode !== 'print') return;
		const printLayout = this.host.printLayout();
		if (immediate) printLayout?.relayoutNow(this.host.model());
		else printLayout?.scheduleRelayout(this.host.model());
	}

	print(): void {
		this.host
			.printLayout()
			?.print(this.host.model(), (message) => emit(this.host.element, 'document-warning', message));
	}
}
