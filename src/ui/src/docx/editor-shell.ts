import { saveOfficeUserName } from '../chrome/account-profile';
import { RIBBON_PREVIEW } from './ribbon-gallery-menu';
import { isDocumentProofingKey, isWordProofingKey } from './proofing-options';
import { spellingAttributes } from './spelling';
import { syncRibbonAddIns } from '../ribbon/add-in-tabs';
import { fieldCodeDisplay } from './field-commands';
import { loadDrawTab } from './draw-loader';
import { attachRibbonHistoryKeys } from './ribbon-history-keys';
import { refitRibbon } from './ribbon-overflow';
import { applyShellLabels } from './shell-labels';
import type { CollaborativeEditor } from 'ooxml-core/collab';
import { SHARED, type CollaborationMarks } from '../bindings/collaboration/marks';
import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorCore } from './editor-core';
import { emit, on } from './events';
import { createRibbon } from './ribbon';
import type { RibbonActionId } from 'ooxml-core/docx/ui';
import { editorStyleText } from './styles';
import { runRibbonCommand } from './editor-commands';
import { createSearchPanel } from './search-panel';
import { closeStoryWhenFindBlurs, editorSearchStories } from './search-story-host';
import { createPrintLayoutController } from './print-layout-view';
import { createPrintEditingBridge } from './print-editing';
import { editableControlShading } from './editable-control-shading';
import { decorationShading, fieldShading } from './field-shading';
import { attachPrintNoteEditing } from './print-note-editing';
import { attachTextBoxStories, textBoxStoryHost } from './text-box-story';
import { attachPrintFloatSelection } from './print-float-selection';
import { attachPrintStoryEditing } from './print-story-editing';
import { moveCursorToBlock } from './print-layout-cursor';
import { ReviewController } from './review-controller';
import { macrosIdle } from '../vba/session/turns';
import { assertReplaceable } from '../files/content-replacement';
import { EditorChrome, type OpenedCloudFile } from './editor-chrome';
import { dispatchDocumentError } from './editor-host';
import { routeRibbonAction } from './ribbon-router';
import { syncTableTab } from './table-tab-context';
import { attachSurfaceNavigation } from './surface-navigation';
import { isImportedName } from 'ooxml-core/docx/layout';
import { documentWordCount } from 'ooxml-core/docx/ui';
import { PageNavigator } from './page-navigator';
import { HeadingNavigator } from './heading-navigator';
import { applyViewOptions } from './view-options';
import { wordRegionContext } from './customization-apply';
import { attachEditorInteractions } from './editor-interactions';
import { attachCanvasClick } from './canvas-click';
import { chartFormatPaneSlot } from './chart-format-pane-slot';
import { fontDownloadOptions, setFontDownloads } from './docx-webfonts';
import type { EditorPdfOptions } from './pdf/editor-pdf';
import { editorPdfContext } from './pdf/pdf-context';
import { attachCopyGate } from './copy-gate';
import { showWordCount } from './word-count-panel';

/** Element-level operations the chrome needs; they stay on the element because they are public API. */
export interface ShellApi {
	setReadOnly(readOnly: boolean): void;
	setDocumentModel(model: DocumentModel | null): void;
	load(
		bytes: Uint8Array | ArrayBuffer,
		fileName: string,
		cloud?: OpenedCloudFile,
		isPicked?: boolean,
	): Promise<void>;
	replaceContent(bytes: Uint8Array): Promise<void>;
	saveBytes(kind?: 'document' | 'template' | 'doc' | 'copy'): Promise<Uint8Array>;
	exportPdf(options?: EditorPdfOptions): Promise<{ bytes: Uint8Array }>;
}

function createChrome(core: EditorCore, api: ShellApi): EditorChrome {
	const { element, shell } = core;
	const host = () => element as unknown as { hiddenActions: readonly RibbonActionId[] };
	return new EditorChrome({
		element,
		model: () => core.model,
		fileGeneration: () => core.fileGeneration,
		openedFile: () => core.openedFile,
		revision: () => core.revision,
		saveCopyOnly: () =>
			!!core.recovery?.requiresCopy ||
			!!core.loaded?.requiresConversionCopy ||
			core.requiresMacroCopy ||
			core.requiresSignatureCopy,
		wordExtension: () => core.wordExtension,
		binaryCopyAvailable: () =>
			core.loaded?.binarySource === 'doc' &&
			(!core.vba.hasProjectChanges ||
				!!(core.loaded.saveBinaryWithVba && core.vba.binaryProjectEdit('word'))),
		ribbon: () => shell.toolbar,
		customDictionary: () => core.runProofing('dictionary'),
		manageAddIns: () => core.inserts.handle({ type: 'officeAddIns', mode: 'myAddIns' }),
		wordCount: () => {
			const doc = core.view?.state.doc;
			return doc ? documentWordCount(doc, element.lang || undefined) : 0;
		},
		showWordCount: (anchor) => {
			const view = core.targetView();
			if (view)
				showWordCount(anchor, view, core.locale, element.lang || undefined, element.shadowRoot!);
		},
		showAccessibility: () => {
			if (!shell.canvas?.parentElement?.querySelector('.dve-accessibility-pane:not([hidden])'))
				routeRibbonAction(core, { type: 'accessibility' }, undefined);
		},
		locale: () => core.locale,
		readOnly: () => core.readOnly,
		setReadOnly: (readOnly) => {
			core.reportReadOnly(() => api.setReadOnly(readOnly));
		},
		newDocument: () => {
			// Not into the room: peers would save the new document over the file they share.
			core.room.stop();
			api.setDocumentModel(null);
		},
		load: (bytes, name, cloud, isPicked) => api.load(bytes, name, cloud, isPicked),
		replaceContent: (bytes) => api.replaceContent(bytes),
		reopen: async (bytes, name) => {
			assertReplaceable({
				open: true,
				shared: core.collab.active || core.room.busy || !!core.room.wanted,
			});
			await api.load(bytes, name, core.cloudFile);
		},
		...(core.recovery ? { recovery: core.recovery } : {}),
		save: (kind) => api.saveBytes(kind),
		macrosIdle: () => macrosIdle(core.vba),
		saveFailed: () => core.collab.drawings?.notSaved(),
		exportPdf: (options) => api.exportPdf(options),
		pdfContext: () => editorPdfContext(core),
		storage: () => core.cloudFile?.storage ?? core.storage,
		live: () => core.live,
		fileProviders: () => core.fileProviders,
		saveStateChanged: (state) => {
			if (state !== 'saving') core.dirtyState.set(state === 'dirty');
			core.live?.refresh();
		},
		print: () => {
			core.mailings?.stopPreview();
			// Update fields before printing (File > Options > Display) first, as Word does.
			void core.updateFieldsBeforePrint().then(() => core.pages.print());
		},
		history: (key) => {
			if (!core.view) return;
			if (core.parts.usesBodyHistory()) core.parts.runHistory(key);
			else runRibbonCommand(core.view, { type: 'history', key }, core.collab.ids);
			if (typeof document.execCommand === 'function') core.targetView()?.focus();
		},
		toggleComments: () => shell.review?.handleComments('toggle'),
		collaborating: () => core.collab.active,
		share: () => {
			const editor = element as unknown as CollaborativeEditor;
			return {
				state: () => editor.collaborationState,
				start: (options) => {
					// The host's prop is this property too; the mark tells the two apart.
					(element as CollaborationMarks)[SHARED] = options;
					editor.collaboration = options;
				},
				stop: () => editor.stopCollaboration(),
			};
		},
		userName: () => core.reviewAuthor,
		setViewMode: (mode) => core.pages.setViewMode(mode),
		setZoom: (percent) => core.pages.setZoom(percent),
		options: () => ({
			locale: core.locale,
			theme: core.theme,
			author: core.reviewAuthor,
			...core.viewOptions.proofing,
			hideSpellingErrors: Boolean(core.model.hideSpellingErrors),
			hideGrammaticalErrors: Boolean(core.model.hideGrammaticalErrors),
			showRuler: Boolean(shell.canvas?.querySelector('.dve-ruler')),
			showMarks: shell.paper?.hasAttribute('data-show-marks') ?? false,
			showBookmarks: core.inserts.bookmarksShown,
			showThumbnails: core.viewOptions.showThumbnails,
			livePreview: core.inserts.livePreview,
			updateFieldsBeforePrint: core.viewOptions.updateFieldsBeforePrint,
			...fontDownloadOptions(core.webfonts),
		}),
		setOption: (key, value) => {
			if (key === 'allowFontDownloads') setFontDownloads(core, value === 'true');
			else if (isWordProofingKey(key)) {
				core.viewOptions.proofing[key] = value === 'true';
				if (key === 'spellCheck') core.view?.setProps({ attributes: spellingAttributes(core) });
			} else if (isDocumentProofingKey(key)) {
				const { view } = core;
				if (view && core.canEditBody() && view.state.doc.attrs[key] !== (value === 'true'))
					view.dispatch(view.state.tr.setDocAttribute(key, value === 'true'));
			} else if (key === 'showBookmarks') core.inserts.setShowBookmarks(value === 'true');
			else if (key === 'livePreview') core.inserts.livePreview = value === 'true';
			else if (key === 'updateFieldsBeforePrint')
				core.viewOptions.updateFieldsBeforePrint = value === 'true';
			else if (key === 'showThumbnails')
				element.toggleAttribute('show-thumbnails', value === 'true');
			else if (key === 'showRuler' || key === 'showMarks') {
				const current =
					key === 'showRuler'
						? Boolean(shell.canvas?.querySelector('.dve-ruler'))
						: (shell.paper?.hasAttribute('data-show-marks') ?? false);
				if (current !== (value === 'true'))
					core.inserts.handle({ type: key === 'showRuler' ? 'ruler' : 'showMarks' });
			} else if (key === 'author') {
				saveOfficeUserName(value);
				// A name the host set stays the host's to manage; it hears of the edit from the store.
				if (element.hasAttribute('review-author')) element.setAttribute('review-author', value);
			} else element.setAttribute(key, value);
		},
		hiddenActions: () => host().hiddenActions,
		setHiddenActions: (ids) => {
			host().hiddenActions = ids as RibbonActionId[];
			emit(element, 'ribbon-customize', host().hiddenActions);
		},
		customization: () => core.viewOptions.customization,
		regionContext: (region) => wordRegionContext(core, region),
		reportError: (error) => dispatchDocumentError(element, error),
		inspectDocument: () => core.formatDialogs.open('inspectDocument'),
		personalInformation: {
			canAllow: () => core.canEditAlone(),
			allow: async () => (await core.inspector()).allowPersonalInformation(),
		},
	});
}

/** Builds the shadow-DOM shell (ribbon, canvas, panels, chrome) once; later calls are no-ops. */
export function buildShell(core: EditorCore, api: ShellApi): void {
	const { element, shell } = core;
	if (shell.paper) {
		attachPrintEditing(core);
		attachSurface(core);
		return;
	}
	element.classList.add('dve-host');
	const root = element.attachShadow({ mode: 'open' });
	const style = document.createElement('style');
	style.textContent = editorStyleText;
	const frame = document.createElement('section');
	frame.className = 'dve-frame';
	shell.frame = frame;
	frame.toggleAttribute('inert', core.isPageBlocked);
	const toolbar = core.surfaceOnly ? undefined : createRibbon(core.locale);
	if (toolbar)
		on(toolbar, 'ribbon-action', (event) =>
			routeRibbonAction(
				core,
				event.detail,
				event.target instanceof HTMLElement ? event.target : undefined,
			),
		);
	toolbar?.addEventListener(RIBBON_PREVIEW, (event) => {
		event.stopPropagation();
		core.inserts.previewPicture(event instanceof CustomEvent ? event.detail : undefined);
	});
	// The colour pickers (ribbon and dialogs) show the document theme's Theme Colors
	// (`openColorGridPopover`).
	frame.addEventListener('docx-document-theme', (event) => {
		if (event instanceof CustomEvent && event.detail) event.detail.theme = core.model.theme;
	});
	// Undo and Redo also work with focus on the ribbon (after a ribbon command), as in Word.
	if (toolbar)
		attachRibbonHistoryKeys(toolbar, (key) =>
			routeRibbonAction(core, { type: 'history', key }, undefined),
		);
	toolbar?.addEventListener('office-ribbon-select', (event) => {
		if (event instanceof CustomEvent && event.detail?.tab === 'table-layout')
			syncTableTab(core, true);
		if (event instanceof CustomEvent && event.detail?.tab === 'draw') void loadDrawTab(core);
	});
	const canvas = document.createElement('main');
	canvas.className = 'dve-canvas';
	const paper = document.createElement('div');
	paper.className = 'dve-paper';
	canvas.append(paper);
	const printLayout = createPrintLayoutController(
		canvas,
		(blockId, offset) => {
			// Imported content is on the page, not in the document: there is no text to go to.
			if (isImportedName(blockId)) return;
			core.pages.setViewMode('draft');
			if (core.view) moveCursorToBlock(core.view, blockId, offset);
		},
		core.imageMedia.source,
		() => core.refreshControls(),
		() => core.reviewDisplayMode,
		() => core.pages.viewMode === 'print',
		() => {
			const fieldCodes = fieldCodeDisplay(core.view?.state);
			return { ...core.fieldOptions, ...(fieldCodes && { fieldCodes }) };
		},
	);

	canvas.append(printLayout.element);
	let scrollFrame: number | undefined;
	canvas.addEventListener(
		'scroll',
		() => {
			if (core.pages.viewMode !== 'print' || scrollFrame !== undefined) return;
			scrollFrame = requestAnimationFrame(() => {
				scrollFrame = undefined;
				if (!element.isConnected || core.pages.viewMode !== 'print') return;
				core.refreshPageStatus();
			});
		},
		{ passive: true },
	);
	shell.printLayout = printLayout;
	if (core.surfaceOnly) {
		frame.append(canvas);
		root.append(style, frame);
		Object.assign(shell, { canvas, paper });
		attachPrintEditing(core);
		attachCanvasClick(core);
		attachSurface(core);
		attachCopyGate(core);
		applyShellLabels(element, paper, core.locale);
		return;
	}
	if (!toolbar) return;
	shell.navigator = new PageNavigator({
		pages: () => printLayout.pageElements(),
		pageSnapshot: (index) => printLayout.pageSnapshot(index),
		version: () => printLayout.layoutVersion(),
		goTo: (page) => {
			printLayout.scrollToPage(page);
			core.refreshControls();
		},
		close: () => element.toggleAttribute('show-thumbnails', false),
	});
	shell.searchPanel = createSearchPanel({
		getView: () => core.view,
		stories: editorSearchStories(core),
		// A story Find opened keeps the caret, as closing Word's Find dialog leaves you in it.
		onClose: () => core.targetView()?.focus(),
	});
	closeStoryWhenFindBlurs(core, shell.searchPanel.element);
	shell.headings = new HeadingNavigator({
		model: () => core.model,
		view: () => core.view,
		stories: editorSearchStories(core),
		goTo: (id) => {
			core.pages.setViewMode('draft');
			if (core.view) moveCursorToBlock(core.view, id, 0);
			core.view?.dispatch(core.view.state.tr.scrollIntoView());
		},
		close: () => {
			shell.headings?.setOpen(false);
			core.refreshControls();
			core.view?.focus();
		},
	});
	shell.searchPanel.setLocale(core.locale);
	const review = new ReviewController({
		getModel: () => core.model,
		setModel: (model) => {
			core.model = model;
		},
		getView: () => core.view,
		getReviewAuthor: () => core.reviewAuthor,
		getReviewMarkup: () => core.reviewMarkup,
		getCollaborationIds: () => core.collab.ids,
		getYjs: () => core.collab.yjs,
		pictureUrl: (partName, contentType) => core.imageMedia.urlFor(partName, contentType),
		canEditComments: () =>
			core.canEditBody() && (!core.collab.active || Boolean(core.collab.yjs?.sharedComments)),
		getPeople: () => core.viewOptions.customization.people,
		getCommentPolicy: () => core.viewOptions.customization.comments,
		getRevisionPolicy: () => core.viewOptions.customization.revisions,
		notifyChange: () => core.notifyChange(),
		refresh: () => core.refreshControls(),
	});
	shell.review = review;
	// Pictures in comments get new URLs when their bytes arrive after the document.
	core.imageMedia.onChange(() => review.commentsPanel.refresh());
	// Print Layout puts the URLs in its pages: lay them out again with the new ones (a TIFF's PNG).
	core.imageMedia.onChange(() => core.pages.relayout());
	review.setLocale(core.locale);
	core.inserts.setLocale(core.locale);
	core.formatDialogs.setLocale(core.locale);
	const body = document.createElement('div');
	body.className = 'dve-body';
	body.dataset.officeAddInDock = '';
	shell.chartFormat = chartFormatPaneSlot(
		{
			view: () => core.targetView(),
			theme: () => core.model.theme,
			locale: () => core.locale,
			canEdit: () => core.canEditBody(),
		},
		core.host.reportError,
	);
	body.append(
		shell.navigator.element,
		shell.headings.element,
		canvas,
		core.inserts.smartArt.pane,
		review.commentsPanel.element,
		shell.chartFormat.element,
		core.formatDialogs.restrictEditingPane,
	);
	const vbaNotices = document.createElement('div');
	shell.vbaNotices = vbaNotices;
	frame.append(toolbar, vbaNotices, shell.searchPanel.element, body);
	const chrome = createChrome(core, api);
	shell.chrome = chrome;
	// A room has the changes of others already; the file is followed again after it.
	element.addEventListener('collaboration-change', () => core.live?.sync());
	chrome.mount(frame, toolbar);
	frame.append(
		core.inserts.linkDialog.element,
		core.inserts.pictureDialog.element,
		core.inserts.smartArt.dialog.element,
		...core.formatDialogs.elements.filter((el) => el !== core.formatDialogs.restrictEditingPane),
		core.inserts.pictureInput,
		core.inserts.changeInput,
		core.inserts.compressDialog.element,
		core.inserts.lookDialog.element,
		core.inserts.removalDialog.element,
		core.inserts.bulletInput,
	);
	if (core.pendingFileName) chrome.fileName = core.pendingFileName;
	root.append(style, frame);
	Object.assign(shell, { toolbar, canvas, paper });
	attachSurface(core);
	attachPrintEditing(core);
	applyRibbonAddIns(core);
	// After the toolbar is registered: the File tab label is localized through the shell.
	chrome.setLocale(core.locale);
	applyViewOptions(core);
	chrome.applyCustomization();
	attachEditorInteractions(core, frame);
	element.setAttribute('role', 'region');
	applyShellLabels(element, paper, core.locale);
}

/** Renders the host's add-in tabs (`ribbonAddIns`) after Word's own, once the ribbon exists. */
export function applyRibbonAddIns(core: EditorCore): void {
	const toolbar = core.shell.toolbar;
	if (!toolbar) return;
	const before = toolbar.querySelector('[data-add-in]');
	syncRibbonAddIns(toolbar, core.ribbonAddIns, { panelClass: 'ribbon-panel' });
	// Equal tabs keep their panels; only new panels change what fits.
	if (toolbar.querySelector('[data-add-in]') !== before) refitRibbon(toolbar);
}

/** Read-only navigation for the surface; reconnection binds it again. */
function attachSurface(core: EditorCore): void {
	core.shell.surfaceNavigation ??= attachSurfaceNavigation(core);
}

/** A disconnected editor releases input listeners; reconnection binds the retained shell again. */
function attachPrintEditing(core: EditorCore): void {
	const { shell } = core;
	shell.printLayout?.connect();
	if (shell.printEditing || !shell.printLayout || !shell.paper) return;
	// Before the bridge, so a selected picture takes the arrow keys ahead of caret navigation.
	shell.textBoxStories = attachTextBoxStories(textBoxStoryHost(core)!);
	shell.printFloats = attachPrintFloatSelection({
		pages: shell.printLayout.element,
		paper: shell.paper,
		view: () => core.view,
		printActive: () => core.pages.viewMode === 'print',
	});
	shell.printEditing = createPrintEditingBridge(
		shell.printLayout.element,
		shell.paper,
		() => core.view,
		shell.printLayout.resolveClick,
		shell.canvas,
		(id, offset) => shell.printLayout?.ensureBlock(id, offset),
		shadedRanges(core),
		() => shell.printLayout?.settle(),
	);
	shell.printEditing.setActive(core.pages.viewMode === 'print');
	const { printLayout } = shell;
	shell.printStoryEditing = attachPrintStoryEditing({
		pages: printLayout.element,
		parts: core.parts,
		model: () => core.model,
		printActive: () => core.pages.viewMode === 'print',
		holdLayout: (held, page) => printLayout.holdLayout(held, page),
		locale: () => core.locale,
	});
	shell.printNoteEditing = attachPrintNoteEditing({
		pages: printLayout.element,
		parts: core.parts,
		model: () => core.model,
		view: () => core.view,
		printActive: () => core.pages.viewMode === 'print',
		holdLayout: (held, page) => printLayout.holdLayout(held, page),
		showBlock: (id, offset) => printLayout.ensureBlock(id, offset),
	});
}

/**
 * What Print Layout shades, painted in this order: editable content controls, fields, the host's
 * decorations over them, and what its proofing services found.
 */
function shadedRanges(core: EditorCore) {
	const editable = editableControlShading(core);
	const fields = fieldShading(core);
	const decorations = decorationShading(core);
	return () => [...editable(), ...fields(), ...decorations(), ...core.inlineProofing.ranges()];
}
