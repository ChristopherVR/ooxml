import type { OverflowMenuEntryId, ToolbarActionId } from 'ooxml-ui/pptx';
import {
	EMPTY_RESOLVED_CUSTOMIZATION,
	filterMenuEntries,
	hiddenOverflowMenuEntries,
	listenForPopupMenuDismiss,
	presentMenuVisibility,
} from 'ooxml-ui/pptx';

import type { Translator } from '../../i18n';
import { createEl } from '../../render';
import { onDocumentPointerDown } from '../outside-pointer';
import type { RibbonHandlers } from './ribbon-types';

/** One entry in a primary-row popover menu (Present options / "..." overflow). */
export interface PrimaryMenuItem {
	label: string;
	run(): void;
	/** Draw a thin separator line above this entry. */
	separatorBefore?: boolean;
}

export interface PrimaryMenuHandle {
	el: HTMLElement;
	toggle(): void;
	close(): void;
	/** Reflect open state on an external trigger (adds `is-active`). */
	isOpen(): boolean;
	/** Replace the entries (the edit state or the host's customisation changed). */
	setItems(items: readonly PrimaryMenuItem[]): void;
}

/**
 * A right-aligned popover menu for the ribbon's quick-access row, closing on
 * selection, an outside pointerdown (same pattern as `makeDropdown`) or Escape,
 * which gives focus back to the button that opened it.
 */
export function makePrimaryMenu(
	doc: Document,
	ariaLabel: string,
	items: readonly PrimaryMenuItem[],
	onOpenChange?: (open: boolean) => void,
): PrimaryMenuHandle {
	const el = createEl(doc, 'div', 'pptxv-primary-menu');
	el.setAttribute('role', 'menu');
	el.setAttribute('aria-label', ariaLabel);
	el.hidden = true;

	let open = false;
	let detachEscape: (() => void) | undefined;
	const setOpen = (next: boolean): void => {
		open = next;
		el.hidden = !next;
		detachEscape?.();
		detachEscape = next
			? listenForPopupMenuDismiss(doc, {
					onDismiss: () => setOpen(false),
					trigger: el.parentElement?.querySelector<HTMLElement>('[aria-haspopup="menu"]'),
				})
			: undefined;
		onOpenChange?.(next);
	};

	const renderItems = (next: readonly PrimaryMenuItem[]): void => {
		el.replaceChildren();
		for (const item of next) {
			if (item.separatorBefore) {
				el.appendChild(createEl(doc, 'div', 'pptxv-primary-menu-sep'));
			}
			const btn = createEl(doc, 'button', 'pptxv-primary-menu-item');
			btn.type = 'button';
			btn.setAttribute('role', 'menuitem');
			btn.textContent = item.label;
			btn.addEventListener('click', () => {
				setOpen(false);
				item.run();
			});
			el.appendChild(btn);
		}
	};
	renderItems(items);

	onDocumentPointerDown(doc, el, (event) => {
		if (open && !el.parentElement?.contains(event.target as Node)) {
			setOpen(false);
		}
	});

	return {
		el,
		toggle: () => setOpen(!open),
		close: () => setOpen(false),
		isOpen: () => open,
		setItems: renderItems,
	};
}

/** The Present split-button dropdown entries (React's `PresentDropdown`). */
export function buildPresentMenuItems(
	t: Translator,
	handlers: RibbonHandlers,
	hiddenActions?: readonly ToolbarActionId[],
): PrimaryMenuItem[] {
	const { slideShow } = handlers;
	const visible = presentMenuVisibility(
		handlers.nav.getCustomization?.() ?? EMPTY_RESOLVED_CUSTOMIZATION,
		hiddenActions,
	);
	const items: PrimaryMenuItem[] = [
		{ label: t('pptx.toolbar.present'), run: () => slideShow.startFromCurrent() },
	];
	if (visible.presenterView) {
		items.push({
			label: t('pptx.slideShow.presenterView'),
			run: () => slideShow.openPresenterView(),
		});
	}
	if (visible.rehearseTimings) {
		items.push({
			label: t('pptx.slideShow.rehearseTimings'),
			run: () => slideShow.startRehearsal(),
		});
	}
	const settingsStart = items.length;
	if (visible.setUpSlideShow) {
		items.push({ label: t('pptx.slideShow.setUp'), run: () => slideShow.openSetUp() });
	}
	if (visible.broadcast) {
		items.push({ label: t('pptx.present.presentOnline'), run: () => slideShow.openBroadcast() });
	}
	if (visible.subtitles) {
		items.push({ label: t('pptx.slideShow.subtitles'), run: () => slideShow.toggleSubtitles() });
	}
	if (items[settingsStart]) {
		items[settingsStart].separatorBefore = true;
	}
	return items;
}

/** One overflow row before the host's customisation and the edit state filter it. */
type OverflowEntry = PrimaryMenuItem & { id: OverflowMenuEntryId };

/**
 * The "..." overflow entries (React's `OverflowMenu`), filtered by the shared
 * `isOverflowMenuEntryAvailable`: the host's hidden dialogs, export and copy
 * switches, on a read-only deck (`canEdit` false or `capabilities.edit:
 * false`) the commands that change the file, and Save as .pptm unless the deck
 * has macros (as React and Vue).
 */
export function buildOverflowMenuItems(
	t: Translator,
	handlers: RibbonHandlers,
	hiddenActions?: readonly ToolbarActionId[],
	canEdit = true,
	hasMacros = false,
): PrimaryMenuItem[] {
	const { file, nav } = handlers;
	const customization = file.getCustomization?.() ?? EMPTY_RESOLVED_CUSTOMIZATION;
	const entries: OverflowEntry[] = [
		{ id: 'png', label: t('pptx.ribbon.exportPng'), run: () => file.exportPng() },
		{ id: 'pdf', label: t('pptx.ribbon.exportPdf'), run: () => file.exportPdf() },
		{ id: 'video', label: t('pptx.ribbon.exportVideo'), run: () => file.exportVideo() },
		{ id: 'gif', label: t('pptx.ribbon.exportGif'), run: () => file.exportGif() },
		{
			id: 'saveAsPptx',
			label: t('pptx.file.saveAsPptxTooltip'),
			run: () => (file.saveAsPptx ? file.saveAsPptx() : file.save()),
		},
		{ id: 'saveAsPpsx', label: t('pptx.file.saveAsPpsxTooltip'), run: () => file.saveAsPpsx() },
		{ id: 'saveAsPptm', label: t('pptx.file.saveAsPptmTooltip'), run: () => file.saveAsPptm() },
		{ id: 'saveAsPpt', label: t('pptx.file.saveAsPptTooltip'), run: () => file.saveAsPpt() },
		// Print leads its group; a hidden entry hands the rule to the next survivor.
		{
			id: 'print',
			label: t('pptx.print.printButton'),
			run: () => file.print(),
			separatorBefore: true,
		},
		{
			id: 'copyImage',
			label: t('pptx.file.copyImageTooltip'),
			run: () => file.copySlideAsImage(),
		},
		{
			id: 'accessibilityCheck',
			label: t('pptx.ribbon.accessibilityCheck'),
			run: () => nav.openAccessibility(),
			separatorBefore: true,
		},
		{
			id: 'keyboardShortcuts',
			label: t('pptx.settings.keyboardShortcuts'),
			run: () => nav.openSettings('shortcuts'),
		},
		{
			id: 'versionHistory',
			label: t('pptx.ribbon.versionHistory'),
			run: () => file.openVersionHistory(),
			separatorBefore: true,
		},
		{
			id: 'documentProperties',
			label: t('pptx.ribbon.documentProperties'),
			run: () => file.openDocumentProperties(),
			separatorBefore: true,
		},
		{
			id: 'passwordProtection',
			label: t('pptx.security.protectPresentation'),
			run: () => file.openPasswordProtection(),
		},
		{
			id: 'fontEmbedding',
			label: t('pptx.ribbon.embedFonts'),
			run: () => file.openFontEmbedding(),
		},
		{
			id: 'digitalSignatures',
			label: t('pptx.viewer.digitalSignatures'),
			run: () => file.openDigitalSignatures(),
		},
	];
	const hidden = hiddenOverflowMenuEntries(customization, { canEdit, hiddenActions, hasMacros });
	return filterMenuEntries(entries, hidden).map(({ id: _id, ...item }) => item);
}
