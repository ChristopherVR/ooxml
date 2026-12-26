import { loadWordTableTools } from 'ooxml-core/docx/ui';
import { loadDocxChartPainter, type DocumentModel, type ThemeCatalog } from 'ooxml-core/docx';
import { lazyDialog } from './lazy-dialog';
import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog';
import type { EditorLocale } from './localization';
import type { WatermarkHost } from './watermark-dialog';
import type { PageBordersHost } from './page-borders-dialog';
import type { PageSetupHost } from './page-setup-dialog';
import type { ZoomHost } from './zoom-dialog';
import type { LineNumberHost } from './line-number-dialog';
import type { ConvertNotesHost } from './convert-notes-dialog';
import type { ColumnsHost } from './columns-dialog';
import { selectedTextBox } from './text-box-commands';
import { blockPageNumbers } from './toc-commands';
import { focusView } from './focus-view';
import type { FormattingRestrictionsHost } from './formatting-restrictions-dialog';
import type { RestrictEditingHost } from './restrict-editing-pane';
import type { BookmarkStories } from './story-bookmarks';
import type { DocumentInspectorHost } from './document-inspector-dialog';

/** The dialogs most documents open some of, as one module. */
const loadSet = () => import('./format-dialog-set');

/** The chart dialogs, once the chart painter has loaded (the chart they insert paints at once). */
const chartDialogs = () =>
	Promise.all([import('./chart-dialogs'), loadDocxChartPainter()]).then(([dialogs]) => dialogs);

export type FormatDialogKind =
	| 'font'
	| 'phoneticGuide'
	| 'textEffects'
	| 'paragraph'
	| 'bookmark'
	| 'pageSetup'
	| 'caption'
	| 'crossReference'
	| 'zoom'
	| 'borders'
	| 'tableProperties'
	| 'splitCells'
	| 'deleteCells'
	| 'insertCells'
	| 'lineNumbers'
	| 'textBox'
	| 'contentControl'
	| 'equation'
	| 'shapeText'
	| 'pageBorders'
	| 'watermark'
	| 'dropCap'
	| 'convertNotes'
	| 'columns'
	| 'multilevelList'
	| 'tracking'
	| 'restrictEditing'
	| 'formattingRestrictions'
	| 'insertChart'
	| 'changeChartType'
	| 'chartData'
	| 'pasteSpecial'
	| 'inspectDocument';

export interface FormatDialogsHost {
	view(): EditorView | undefined;
	reportError?(error: Error): void;
	/** Inserts a picture at the selection, for Paste Special's picture formats. */
	insertPicture?(this: void, file: File): Promise<boolean>;
	/** Header/footer edits use the main document's history; notes use their own. */
	historyView?(): EditorView | undefined;
	/** Recording preferences always belong to the main document, including while editing a story. */
	reviewView?(): EditorView | undefined;
	model(): DocumentModel;
	/** Whether edits are recorded as tracked changes. */
	recordsChanges?(): boolean;
	canDefineList?(): boolean;
	/** Page Setup edits the section holding the selection. */
	pageSetup?: Omit<PageSetupHost, 'restoreFocus'>;
	/** View > Zoom: the current zoom and how to change it. */
	zoom?: Omit<ZoomHost, 'restoreFocus'>;
	lineNumbers?: Omit<LineNumberHost, 'restoreFocus'>;
	pageBorders?: Omit<PageBordersHost, 'restoreFocus'>;
	watermark?: Omit<WatermarkHost, 'restoreFocus'>;
	columns?: Omit<ColumnsHost, 'restoreFocus'>;
	/** References > Footnotes > Convert Notes. */
	convertNotes?: Omit<ConvertNotesHost, 'restoreFocus'>;
	/** Review > Restrict Editing: the document's protection and how to change it. */
	restrictEditing?: Omit<RestrictEditingHost, 'view' | 'chooseStyles'>;
	/** Review > Restrict Editing > Formatting restrictions > Settings. */
	formattingRestrictions?: Pick<FormattingRestrictionsHost, 'canEdit' | 'store'>;
	/** Insert > Bookmark: the bookmarks of every story; without it, those of the view. */
	bookmarks?(this: void): Promise<BookmarkStories>;
	/** File > Info > Inspect Document: removing what the inspector finds. */
	inspector?(this: void): Promise<Omit<DocumentInspectorHost, 'model' | 'restoreFocus'>>;
	/** The document theme, for chart previews. */
	theme?(): ThemeCatalog | undefined;
	/** The host's font names for the Font dialog (`customization.fontFamilies`); none: Word's. */
	fontFamilies?(): readonly string[] | undefined;
}

/** The Font and Paragraph dialogs opened from the ribbon's group launchers. */
export class FormatDialogs {
	private readonly dialogs: Record<FormatDialogKind, FormatDialog>;

	constructor(private readonly host: FormatDialogsHost) {
		const charts = { view: () => host.view(), theme: () => host.theme?.() };
		const failed = (error: Error) => host.reportError?.(error);
		// Each dialog is built on first open from a module loaded then, so an editor that never
		// opens one does not download it. `lazyDialog` holds the open while the module loads.
		const lazy = (load: () => Promise<FormatDialog>) => lazyDialog(load, failed);
		const restoreFocus = () => focusView(host.view());
		this.dialogs = {
			font: lazy(() =>
				loadSet().then((m) =>
					m.createFontDialog(
						() => host.view(),
						() => host.historyView?.() ?? host.view(),
						() => host.fontFamilies?.(),
					),
				),
			),
			paragraph: lazy(() =>
				loadSet().then((m) =>
					m.createParagraphDialog(
						() => host.view(),
						() => host.model(),
					),
				),
			),
			bookmark: lazy(() =>
				Promise.all([loadSet(), host.bookmarks?.()]).then(([m, stories]) =>
					m.createBookmarkDialog(() => host.view(), stories),
				),
			),
			caption: lazy(() =>
				loadSet().then((m) =>
					m.createCaptionDialog(
						() => host.view(),
						() => host.model(),
					),
				),
			),
			crossReference: lazy(() =>
				loadSet().then((m) =>
					m.createCrossReferenceDialog(
						() => host.view(),
						() => host.model(),
						(id) => blockPageNumbers(host.model()).get(id),
					),
				),
			),
			zoom: lazy(() =>
				loadSet().then((m) =>
					m.createZoomDialog({
						...(host.zoom ?? {
							percent: () => 100,
							setPercent: () => {},
							fitPercent: () => 100,
							fit: () => {},
						}),
						restoreFocus,
					}),
				),
			),
			pageSetup: lazy(() =>
				loadSet().then((m) =>
					m.createPageSetupDialog({
						...(host.pageSetup ?? {
							section: () => undefined,
							canEdit: () => false,
							apply: () => {},
						}),
						restoreFocus,
					}),
				),
			),
			borders: lazy(() => loadSet().then((m) => m.createBordersDialog(() => host.view()))),
			tableProperties: lazy(() =>
				Promise.all([loadSet(), loadWordTableTools()]).then(([m, tools]) =>
					m.createTablePropertiesDialog(
						() => host.view(),
						() => host.model(),
						tools,
					),
				),
			),
			splitCells: lazy(() => loadSet().then((m) => m.createSplitCellsDialog(() => host.view()))),
			deleteCells: lazy(() =>
				loadSet().then((m) => m.createCellsDialog('delete', () => host.view())),
			),
			insertCells: lazy(() =>
				loadSet().then((m) => m.createCellsDialog('insert', () => host.view())),
			),
			pasteSpecial: lazy(() =>
				loadSet().then((m) => m.createPasteSpecialDialog(() => host.view(), host.insertPicture)),
			),
			watermark: lazy(() =>
				import('./watermark-dialog').then((m) =>
					m.createWatermarkDialog({
						...(host.watermark ?? {
							current: () => undefined,
							canEdit: () => false,
							apply: () => {},
						}),
						restoreFocus,
					}),
				),
			),
			pageBorders: lazy(() =>
				loadSet().then((m) =>
					m.createPageBordersDialog({
						...(host.pageBorders ?? {
							section: () => undefined,
							canEdit: () => false,
							apply: () => {},
						}),
						restoreFocus,
					}),
				),
			),
			textBox: lazy(() => loadSet().then((m) => m.createTextBoxDialog(() => host.view()))),
			contentControl: lazy(() =>
				loadSet().then((m) => m.createContentControlDialog(() => host.view())),
			),
			equation: lazy(() =>
				loadSet().then((m) => m.createEquationDialog(() => host.view(), host.reportError)),
			),
			shapeText: lazy(() => loadSet().then((m) => m.createShapeTextDialog(() => host.view()))),
			lineNumbers: lazy(() =>
				loadSet().then((m) =>
					m.createLineNumberDialog({
						...(host.lineNumbers ?? {
							section: () => undefined,
							canEdit: () => false,
							apply: () => {},
						}),
						restoreFocus,
					}),
				),
			),
			dropCap: lazy(() => loadSet().then((m) => m.createDropCapDialog(() => host.view()))),
			convertNotes: lazy(() =>
				loadSet().then((m) =>
					m.createConvertNotesDialog({
						...(host.convertNotes ?? {
							counts: () => ({ footnotes: 0, endnotes: 0 }),
							canEdit: () => false,
							apply: () => {},
						}),
						restoreFocus,
					}),
				),
			),
			columns: lazy(() =>
				loadSet().then((m) =>
					m.createColumnsDialog({
						...(host.columns ?? {
							section: () => undefined,
							canEdit: () => false,
							apply: () => {},
						}),
						gutterAtTop: () => host.model()?.gutterAtTop,
						restoreFocus,
					}),
				),
			),
			multilevelList: lazy(() =>
				loadSet().then((m) =>
					m.createMultilevelListDialog(
						() => host.view(),
						() => host.model(),
						() => host.canDefineList?.() ?? true,
					),
				),
			),
			// The chart dialogs, and the painter of the chart they insert, load on first use.
			insertChart: lazy(() => chartDialogs().then((m) => m.createChartTypeDialog(charts, false))),
			changeChartType: lazy(() =>
				chartDialogs().then((m) => m.createChartTypeDialog(charts, true)),
			),
			chartData: lazy(() => chartDialogs().then((m) => m.createChartDataDialog(charts))),
			restrictEditing: lazy(() =>
				import('./restrict-editing-pane').then((m) =>
					m.createRestrictEditingPane({
						view: () => (host.reviewView ? host.reviewView() : host.view()),
						protection: () => host.restrictEditing?.protection(),
						apply: (protection) => host.restrictEditing?.apply(protection),
						user: () => host.restrictEditing?.user(),
						chooseStyles: (opener) => this.dialogs.formattingRestrictions.open(opener),
						highlight: () => host.restrictEditing?.highlight() ?? true,
						setHighlight: (on) => host.restrictEditing?.setHighlight(on),
					}),
				),
			),
			formattingRestrictions: lazy(() =>
				import('./formatting-restrictions-dialog').then((m) =>
					m.createFormattingRestrictionsDialog({
						view: () => host.view(),
						model: () => host.model(),
						...(host.formattingRestrictions ?? { canEdit: () => false, store: () => {} }),
					}),
				),
			),
			inspectDocument: lazyDialog(
				() =>
					Promise.all([import('./document-inspector-dialog'), host.inspector?.()]).then(
						([m, inspector]) =>
							m.createDocumentInspectorDialog({
								model: () => host.model(),
								...(inspector ?? { blocked: () => 'readOnly', remove: () => false }),
								restoreFocus: () => focusView(host.view()),
							}),
					),
				failed,
			),
			phoneticGuide: lazy(() =>
				import('./text-dialog-set').then((m) =>
					m.createPhoneticGuideDialog(
						() => host.view(),
						() => host.historyView?.() ?? host.view(),
						() => host.fontFamilies?.(),
						() => host.recordsChanges?.() ?? false,
					),
				),
			),
			textEffects: lazy(() =>
				import('./text-dialog-set').then((m) =>
					m.createTextEffectsDialog(
						() => host.view(),
						() => host.historyView?.() ?? host.view(),
					),
				),
			),
			tracking: lazy(() =>
				loadSet().then((m) =>
					m.createReviewOptionsDialog(() => (host.reviewView ? host.reviewView() : host.view())),
				),
			),
		};
	}

	/** The Restrict Editing pane docks beside the page; the shell mounts it, not the frame. */
	get restrictEditingPane(): HTMLElement {
		return this.dialogs.restrictEditing.element;
	}

	get elements(): HTMLElement[] {
		return Object.values(this.dialogs).map((dialog) => dialog.element);
	}

	get list(): FormatDialog[] {
		return Object.values(this.dialogs);
	}

	/** Opens `kind`, closing the other one first. */
	open(requested: FormatDialogKind, opener?: HTMLElement): void {
		// A simple text box is drawn as a shape, but its text is edited in the Text Box dialog.
		const view = this.host.view();
		const kind =
			requested === 'shapeText' && view && selectedTextBox(view.state) ? 'textBox' : requested;
		for (const [name, dialog] of Object.entries(this.dialogs))
			if (name !== kind && dialog.isOpen) dialog.close();
		this.dialogs[kind].open(opener);
	}

	closeAll(): void {
		for (const dialog of this.list) if (dialog.isOpen) dialog.close();
	}

	setLocale(locale: EditorLocale): void {
		for (const dialog of this.list) dialog.setLocale(locale);
	}
}
