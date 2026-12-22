import type { EditorCore } from './editor-core';
import { WORD_PROOFING_DEFAULTS, type WordProofingOptions } from './proofing-options';
import type { ReadAloudOptions } from './read-aloud-session';
import { findLocalizedControl } from './localization';
import type { RibbonActionId } from 'ooxml-core/docx/ui';
import { applyRibbonVisibility } from './ribbon-visibility';
import { setFontFamilyItems } from './ribbon-combo';
import { mergeHiddenActions } from 'ooxml-core/embedding';
import { applyHostRibbonTabs } from '../embedding/host-ribbon-tabs';
import {
	EMPTY_WORD_CUSTOMIZATION,
	type ResolvedWordCustomization,
	type WordCustomization,
} from './customization';
import { HEADER_FOOTER_CUES } from './print-story-cues';

/** Host-controlled UI customisation; each value maps to one element property and attribute. */
export class ViewOptions {
	showThumbnails = false;
	showToolbar = true;
	readonly proofing: WordProofingOptions = { ...WORD_PROOFING_DEFAULTS };
	/** File > Options > Display: Update fields before printing (Word's default is off). */
	updateFieldsBeforePrint = false;
	/** The host's Read Aloud options (`readAloud`); none keeps the defaults. */
	readAloud: ReadAloudOptions | null = null;
	hiddenActions: readonly RibbonActionId[] = [];
	/** The host's `customization` object, as given. */
	customizationInput: WordCustomization | null = null;
	/** `customizationInput` resolved for the render sites. */
	customization: ResolvedWordCustomization = EMPTY_WORD_CUSTOMIZATION;
}

/** Pushes the current options into the built shell; a no-op until the element connects. */
export function applyViewOptions(core: EditorCore): void {
	const { toolbar, navigator, printLayout } = core.shell;
	const { showThumbnails, showToolbar, hiddenActions, customization } = core.viewOptions;
	navigator?.setOpen(showThumbnails);
	printLayout?.element.classList.toggle(HEADER_FOOTER_CUES, customization.headerFooterCues);
	if (!toolbar) return;
	setFontFamilyItems(toolbar, customization.fontFamilies);
	// First: the user's layout does not move the groups of a tab the host removed.
	applyHostRibbonTabs(toolbar, customization.hiddenTabs);
	applyRibbonVisibility(
		toolbar,
		showToolbar,
		mergeHiddenActions(hiddenActions, customization.hiddenActions),
	);
	findLocalizedControl(toolbar, 'Page thumbnails')?.setAttribute(
		'aria-pressed',
		String(showThumbnails),
	);
}
