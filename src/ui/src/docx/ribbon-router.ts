import { openDesignMenu } from './design-ribbon-controls';
import type { EditorCore } from './editor-core';
import type { RibbonAction } from './ribbon';
import { runRibbonCommand } from './editor-commands';
import { sortRefused } from './sort-commands';
import { runListAction } from './list-commands';
import { focusView } from './focus-view';
import { copyOrCut, pasteClipboard } from './context-menu-actions';
import { translate } from './localization';
import { emit } from './events';
import { insertCoverPage } from './cover-page';
import { openTablePicker } from './table-picker';
import { openShapePicker } from './shape-picker';
import { selectNextObject } from './go-to';
import { closeRibbonPopover } from './ribbon-popover';
import { setHeadingLevel } from './heading-commands';
import { readAloudAvailable } from './read-aloud';
import { showWordCount } from './word-count-panel';
import { inkHidden, setInkHidden } from './ink-visibility';
import { syncSpellingButton } from './spelling';
import { applyParagraphFormat, readParagraphFormat } from './paragraph-format';
import { selectAll } from 'prosemirror-commands';
import { toggleFormatPainter } from './format-painter';
import { withHeaderFooterDistance } from './header-footer-position';
import { loadWordReferences, loadWordTableTools } from 'ooxml-core/docx/ui';
import { applyFontFormat } from './font-format';
import { referencesReason } from './references-ribbon';
import { closeRibbonOverflow } from './ribbon-overflow';
import { loadDrawTab } from './draw-loader';

/** Routes a ribbon action to the controller that owns it. */
export function routeRibbonAction(
	core: EditorCore,
	action: RibbonAction,
	opener?: HTMLElement,
): void {
	if (action.type === 'macros') {
		void core.vba.open('macros');
		return;
	}
	if (
		((action.type === 'formatDialog' && action.kind === 'tableProperties') ||
			(action.type === 'tableTab' && action.key === 'margins')) &&
		opener?.closest('.ribbon-overflow-panel')
	) {
		opener =
			core.shell.toolbar?.querySelector<HTMLElement>(
				'.ribbon-overflow-button[aria-expanded="true"]',
			) ?? undefined;
		closeRibbonOverflow();
	}
	if (action.type === 'view') {
		core.pages.setViewMode(action.value);
		return;
	}
	if (action.type === 'outline') {
		core.pages.views.run(action);
		return;
	}
	if (core.pages.viewMode === 'read') return;
	if (action.type === 'compareDocuments') {
		const generation = core.loadGeneration;
		void import('./compare-dialog')
			.then(({ openCompareDialog }) => {
				if (generation === core.loadGeneration && core.element.isConnected)
					openCompareDialog(core, action.combine ? 'combine' : 'compare');
			})
			.catch((error: unknown) => core.host.reportError(error));
		return;
	}
	if (action.type === 'accessibility') {
		const generation = core.loadGeneration;
		void import('./accessibility-pane')
			.then(({ toggleAccessibilityPane }) => {
				if (generation === core.loadGeneration && core.element.isConnected)
					toggleAccessibilityPane(core, opener);
			})
			.catch((error: unknown) => core.host.reportError(error));
		return;
	}
	if (action.type === 'references') {
		if (referencesReason(core, action.key)) return;
		core.mailings?.stopPreview();
		const generation = core.loadGeneration;
		const view = core.view;
		const selection = view?.state.selection;
		void Promise.all([import('./references/controller'), loadWordReferences()])
			.then(([{ runReferences }, references]) => {
				if (
					view &&
					view === core.view &&
					generation === core.loadGeneration &&
					selection?.eq(view.state.selection) &&
					!referencesReason(core, action.key)
				)
					runReferences(references, core, view, action.key);
			})
			.catch((error: unknown) => core.host.reportError(error));
		return;
	}
	if (action.type === 'tableTab') {
		const generation = core.loadGeneration;
		const view = core.targetView();
		const selection = view?.state.selection;
		void Promise.all([import('./table-tab-actions'), loadWordTableTools()])
			.then(([{ runTableTabAction }, tools]) => {
				if (
					generation === core.loadGeneration &&
					view === core.targetView() &&
					view?.state.selection === selection
				)
					runTableTabAction(core, action, tools, opener);
			})
			.catch((error: unknown) => core.host.reportError(error));
		return;
	}
	if (action.type === 'mailings') {
		if (core.loading || !core.canEditAlone()) return;
		const generation = core.loadGeneration;
		const view = core.view;
		void import('./mailings/controller')
			.then(({ MailingsController }) => {
				if (view !== core.view || generation !== core.loadGeneration) return;
				return (core.mailings ??= new MailingsController(core)).run(action.key, opener);
			})
			.catch((error: unknown) => core.host.reportError(error));
		return;
	}
	core.mailings?.stopPreview();
	if (action.type === 'arrange') {
		const target = core.targetView();
		const state = target?.state;
		void import('./arrange-controller')
			.then(({ runArrange }) => {
				if (
					target &&
					state &&
					target === core.targetView() &&
					!target.isDestroyed &&
					target.state.doc === state.doc &&
					target.state.selection.eq(state.selection)
				)
					runArrange(core, target, action);
			})
			.catch(core.host.reportError);
		return;
	}
	const { inserts, pages, parts, shell } = core;
	if (action.type === 'documentDesign') {
		void openDesignMenu(core, action.menu).catch(core.host.reportError);
		return;
	}
	if (action.type === 'help') {
		core.element.ownerDocument.defaultView?.open(
			'https://christophervr.github.io/ooxml/docx/',
			'_blank',
			'noopener,noreferrer',
		);
		return;
	}
	if (action.type === 'chart' && action.key === 'format') {
		shell.chartFormat?.open(action.target);
		return;
	}
	if (action.type === 'draw') {
		void loadDrawTab(core).then((draw) => draw.handleDrawAction(core, action));
		return;
	}
	if (inserts.handle(action)) return;
	const target = core.targetView();
	if (action.type === 'history' && parts.usesBodyHistory()) {
		parts.runHistory(action.key);
	} else if (action.type === 'clipboard') {
		if (!target || (action.key !== 'copy' && !target.editable)) return;
		// `copy: false` hides Cut and Copy; the action itself refuses too, since `copyOrCut` falls
		// back to the async clipboard where the copy event gate never runs.
		if (action.key !== 'paste' && core.viewOptions.customization.blockCopy) return;
		const done =
			action.key === 'paste'
				? pasteClipboard(target, action.plainText)
				: copyOrCut(target, action.key);
		void done.then((ok) => {
			if (!ok)
				emit(core.element, 'document-warning', translate(core.locale, 'menu.clipboardDenied'));
		});
	} else if (action.type === 'underline' && target?.editable && !core.readOnly) {
		applyFontFormat(target, { underline: action.value });
		focusView(target);
	} else if (action.type === 'search') shell.searchPanel?.open(action.focus);
	else if (action.type === 'selectAll' && target) {
		selectAll(target.state, target.dispatch);
		focusView(target);
	} else if (action.type === 'formatPainter' && target)
		toggleFormatPainter(target, (on) =>
			shell.toolbar
				?.querySelector('[aria-label="Format painter"], [data-localearialabel="Format painter"]')
				?.setAttribute('aria-pressed', String(on)),
		);
	else if (action.type === 'headerFooterLink') parts.toggleLink();
	else if (action.type === 'headerFooterPosition') {
		const context = parts.headerFooterContext();
		if (context)
			pages.changeHeaderFooter((model) =>
				withHeaderFooterDistance(model, context.index, action.kind, action.inches),
			);
	} else if (action.type === 'headerFooterClose')
		parts.closeHeaderFooter(shell.canvas, shell.paper);
	else if (action.type === 'headerFooterNavigate')
		parts.navigate(action.target, shell.canvas, shell.paper);
	else if (action.type === 'formatDialog') core.formatDialogs.open(action.kind, opener);
	else if (
		action.type === 'insertParts' ||
		action.type === 'quickPart' ||
		action.type === 'headerFooterRemove' ||
		action.type === 'headerFooterEdit' ||
		(action.type === 'headerFooter' && action.design && action.design !== 'blank')
	)
		void import('./insert-parts-open')
			.then((m) => m.insertPartsAction(core, action, opener))
			.catch((error: unknown) => core.host.reportError(error));
	else if (action.type === 'pageNumber' || action.type === 'headerFooter') {
		const done =
			action.type === 'pageNumber'
				? pages.insertPageNumber(
						action.position,
						action.align,
						action.style,
						parts.activeHeaderFooterSlot(),
					)
				: pages.insertHeaderFooter(action.kind, action.slot);
		if (done) parts.render(shell.canvas, shell.paper, true);
	} else if (action.type === 'coverPage' && target) {
		const title = Object.values(core.model.paragraphStyles?.styles ?? {}).find(
			(style) => style.id === 'Title' || style.name === 'Title',
		);
		insertCoverPage(
			target,
			{
				title: translate(core.locale, 'Document title'),
				subtitle: translate(core.locale, 'Document subtitle'),
				author: core.reviewAuthor,
				date: new Intl.DateTimeFormat(core.locale, { dateStyle: 'long' }).format(new Date()),
			},
			title?.id,
		);
		focusView(target);
	} else if (action.type === 'shapePicker' && target) {
		const anchor = shell.toolbar?.querySelector<HTMLElement>(
			'[aria-label="Shapes"], [data-localearialabel="Shapes"]',
		);
		if (anchor)
			openShapePicker(
				anchor,
				(preset) => {
					inserts.shapeTool.arm(preset);
					focusView(target);
				},
				closeRibbonPopover,
			);
	} else if (action.type === 'tablePicker' && target) {
		const anchor = shell.toolbar?.querySelector<HTMLElement>(
			'[aria-label="Insert table"], [data-localearialabel="Insert table"]',
		);
		if (anchor)
			openTablePicker(
				anchor,
				(rows, columns) => {
					runRibbonCommand(target, { type: 'table', rows, columns }, core.collab.ids);
					focusView(target);
				},
				closeRibbonPopover,
			);
	} else if (action.type === 'goTo' && target) {
		const anchor = shell.toolbar?.querySelector<HTMLElement>(
			'[aria-label="Find options"], [data-localearialabel="Find options"]',
		);
		if (anchor)
			void Promise.all([import('./go-to-panel'), import('./story-bookmarks')])
				.then(([panel, stories]) => {
					if (target.isDestroyed || !anchor.isConnected) return;
					panel.openGoToPanel(
						anchor,
						target,
						core.model,
						closeRibbonPopover,
						stories.bookmarkStories(core),
					);
				})
				.catch((error: unknown) => core.host.reportError(error));
	} else if (action.type === 'selectObjects' && target) {
		selectNextObject(target);
	} else if (action.type === 'addText' && target) {
		if (!setHeadingLevel(target, core.model, action.level))
			emit(core.element, 'document-warning', 'This document has no heading styles to apply.');
		focusView(target);
	} else if (action.type === 'readAloud' && target) {
		if (!readAloudAvailable())
			emit(core.element, 'document-warning', 'This browser cannot read text aloud.');
		else core.readAloud.toggle();
	} else if (action.type === 'zoomFit') pages.zoomTo(action.mode);
	else if (action.type === 'wordCount') {
		const anchor = shell.toolbar?.querySelector<HTMLElement>(
			'[aria-label="Word count"], [data-localearialabel="Word count"]',
		);
		if (anchor && target) showWordCount(anchor, target, core.locale);
	} else if (action.type === 'spelling' && target) {
		if (core.viewOptions.customization.proofing.spelling) core.runProofing('spelling');
		else {
			target.dom.spellcheck = !target.dom.spellcheck;
			syncSpellingButton(shell.toolbar, target);
		}
	} else if (action.type === 'hideInk') {
		setInkHidden(core, !inkHidden(core));
	} else if (action.type === 'proofing') {
		core.runProofing(action.command);
	} else if (action.type === 'navigation') {
		shell.headings?.setOpen(!shell.headings.isOpen);
		core.refreshControls();
	} else if (action.type === 'thumbnails')
		core.element.toggleAttribute('show-thumbnails', !core.viewOptions.showThumbnails);
	else if (action.type === 'zoom') pages.setZoom(action.value);
	else if (action.type === 'list' && target) {
		runListAction(target, action.key, core.model);
		focusView(target);
	} else if (action.type === 'print') pages.print();
	else if (action.type === 'insertNote') parts.insertNote(action.kind, shell.canvas, shell.paper);
	else if (action.type === 'convertNotes') parts.convertNotes(action.selection);
	else if (action.type === 'page') pages.changePageSetup(action.key, action.value);
	else if (action.type === 'sectionBreak') pages.insertSectionBreak(action.kind);
	else if (action.type === 'evenOddHeaders') pages.toggleEvenOddHeaders();
	else if (action.type === 'pageColor') pages.setPageColor(action.value, action.theme);
	else if (action.type === 'hyphenation') pages.setHyphenation(action.value);
	else if (action.type === 'suppressLineNumbers' && target) {
		applyParagraphFormat(target, {
			suppressLineNumbers:
				readParagraphFormat(target.state, core.model).suppressLineNumbers !== true,
		});
		pages.syncControls();
		focusView(target);
	} else if (action.type === 'reviewDisplay') {
		core.setReviewDisplay(action.value);
	} else if (action.type === 'reviewMarkup') {
		core.setReviewMarkup(action.value);
	} else if (action.type === 'review') shell.review?.handleReview(action.key);
	else if (action.type === 'comments') shell.review?.handleComments(action.key);
	else if (target) {
		if (action.type === 'sort' && target.editable && sortRefused(target.state))
			core.host.reportError(
				new Error(
					translate(core.locale, 'To sort, select paragraphs in one piece, outside a table.'),
				),
			);
		runRibbonCommand(target, action, core.collab.ids);
		focusView(target);
	}
}
