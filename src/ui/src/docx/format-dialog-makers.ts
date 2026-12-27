// How each of the format dialogs of `format-dialogs.ts` is made, from modules that load then too:
// an editor that opens none downloads nothing of it.
import { loadDocxChartPainter } from 'ooxml-core/docx';
import { loadWordTableTools } from 'ooxml-core/docx/ui';
import { focusView } from './focus-view';
import type { FormatDialog } from './font-dialog';
import type { FormatDialogKind, FormatDialogsHost } from './format-dialogs';

/** The dialogs most documents open some of, as one module. */
const loadSet = () => import('./format-dialog-set');

/** The chart dialogs, once the chart painter has loaded (the chart they insert paints at once). */
const chartDialogs = () =>
	Promise.all([import('./chart-dialogs'), loadDocxChartPainter()]).then(([dialogs]) => dialogs);

/** Makes the dialog `kind`; `open` opens another one from it. */
export function makeFormatDialog(
	kind: FormatDialogKind,
	host: FormatDialogsHost,
	open: (kind: FormatDialogKind, opener?: HTMLElement) => void,
): Promise<FormatDialog> {
	const charts = { view: () => host.view(), theme: () => host.theme?.() };
	const restoreFocus = () => focusView(host.view());
	const makers: Record<FormatDialogKind, () => Promise<FormatDialog>> = {
		font: () =>
			loadSet().then((m) =>
				m.createFontDialog(
					() => host.view(),
					() => host.historyView?.() ?? host.view(),
					() => host.fontFamilies?.(),
				),
			),
		paragraph: () =>
			loadSet().then((m) =>
				m.createParagraphDialog(
					() => host.view(),
					() => host.model(),
				),
			),
		bookmark: () =>
			Promise.all([loadSet(), host.bookmarks?.()]).then(([m, stories]) =>
				m.createBookmarkDialog(() => host.view(), stories),
			),
		caption: () =>
			loadSet().then((m) =>
				m.createCaptionDialog(
					() => host.view(),
					() => host.model(),
				),
			),
		crossReference: () =>
			Promise.all([loadSet(), import('./toc-commands')]).then(([m, { blockPageNumbers }]) =>
				m.createCrossReferenceDialog(
					() => host.view(),
					() => host.model(),
					(id) => blockPageNumbers(host.model()).get(id),
				),
			),
		zoom: () =>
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
		pageSetup: () =>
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
		borders: () => loadSet().then((m) => m.createBordersDialog(() => host.view())),
		tableProperties: () =>
			Promise.all([loadSet(), loadWordTableTools()]).then(([m, tools]) =>
				m.createTablePropertiesDialog(
					() => host.view(),
					() => host.model(),
					tools,
				),
			),
		splitCells: () => loadSet().then((m) => m.createSplitCellsDialog(() => host.view())),
		deleteCells: () => loadSet().then((m) => m.createCellsDialog('delete', () => host.view())),
		insertCells: () => loadSet().then((m) => m.createCellsDialog('insert', () => host.view())),
		pasteSpecial: () =>
			loadSet().then((m) => m.createPasteSpecialDialog(() => host.view(), host.insertPicture)),
		watermark: () =>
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
		pageBorders: () =>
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
		textBox: () => loadSet().then((m) => m.createTextBoxDialog(() => host.view())),
		contentControl: () => loadSet().then((m) => m.createContentControlDialog(() => host.view())),
		equation: () =>
			loadSet().then((m) => m.createEquationDialog(() => host.view(), host.reportError)),
		shapeText: () => loadSet().then((m) => m.createShapeTextDialog(() => host.view())),
		lineNumbers: () =>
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
		dropCap: () => loadSet().then((m) => m.createDropCapDialog(() => host.view())),
		convertNotes: () =>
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
		columns: () =>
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
		multilevelList: () =>
			loadSet().then((m) =>
				m.createMultilevelListDialog(
					() => host.view(),
					() => host.model(),
					() => host.canDefineList?.() ?? true,
				),
			),
		// The chart dialogs, and the painter of the chart they insert, load on first use.
		insertChart: () => chartDialogs().then((m) => m.createChartTypeDialog(charts, false)),
		changeChartType: () => chartDialogs().then((m) => m.createChartTypeDialog(charts, true)),
		chartData: () => chartDialogs().then((m) => m.createChartDataDialog(charts)),
		restrictEditing: () =>
			import('./restrict-editing-pane').then((m) =>
				m.createRestrictEditingPane({
					view: () => (host.reviewView ? host.reviewView() : host.view()),
					protection: () => host.restrictEditing?.protection(),
					apply: (protection) => host.restrictEditing?.apply(protection),
					user: () => host.restrictEditing?.user(),
					chooseStyles: (opener) => open('formattingRestrictions', opener),
					highlight: () => host.restrictEditing?.highlight() ?? true,
					setHighlight: (on) => host.restrictEditing?.setHighlight(on),
				}),
			),
		formattingRestrictions: () =>
			import('./formatting-restrictions-dialog').then((m) =>
				m.createFormattingRestrictionsDialog({
					view: () => host.view(),
					model: () => host.model(),
					...(host.formattingRestrictions ?? { canEdit: () => false, store: () => {} }),
				}),
			),
		inspectDocument: () =>
			Promise.all([import('./document-inspector-dialog'), host.inspector?.()]).then(
				([m, inspector]) =>
					m.createDocumentInspectorDialog({
						model: () => host.model(),
						...(inspector ?? { blocked: () => 'readOnly', remove: () => false }),
						restoreFocus: () => focusView(host.view()),
					}),
			),
		phoneticGuide: () =>
			import('./text-dialog-set').then((m) =>
				m.createPhoneticGuideDialog(
					() => host.view(),
					() => host.historyView?.() ?? host.view(),
					() => host.fontFamilies?.(),
					() => host.recordsChanges?.() ?? false,
				),
			),
		textEffects: () =>
			import('./text-dialog-set').then((m) =>
				m.createTextEffectsDialog(
					() => host.view(),
					() => host.historyView?.() ?? host.view(),
				),
			),
		tracking: () =>
			loadSet().then((m) =>
				m.createReviewOptionsDialog(() => (host.reviewView ? host.reviewView() : host.view())),
			),
	};
	return makers[kind]();
}
