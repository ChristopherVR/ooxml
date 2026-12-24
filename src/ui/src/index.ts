import { defineChartDataSheet, defineChartFormatPane, registerControls } from './controls';
import { definePresence } from './presence';
import { defineSmartArt, defineSmartArtPicker, defineSmartArtTextPane } from './smartart';
import { TEAMS_TAGS, registerTeams } from './teams/index';
import { installOfficeUiTheme } from './theme';

export * from './base';
export * from './controls';
export * from './glyph';
export * from './icons';
export * from './embedding/index';
export * from './ribbon/add-in-tabs';
export { defineOfficeAddInsDialog } from './ribbon/add-in-dialog';
export {
	askOfficeSaveConflict,
	defineOfficeSaveConflict,
	isSaveCancelled,
	SaveCancelledError,
	saveResolvingConflicts,
	type ConflictAwareResult,
	type ConflictAwareSave,
	type OfficeSaveConflictOptions,
	type SaveConflictAnswer,
	type SaveConflictRequest,
} from './files/save-conflicts';
export { defineOfficeRibbonCustomizer } from './ribbon/customize/define';
export { defineOfficeProofingDialog } from './proofing/define';
export {
	setOfficeAddInRuntime,
	type OfficeAddInRuntime,
	type OfficeAddInSelection,
} from './ribbon/add-in-runtime-settings';
export { connectOfficeAddIn, type OfficeAddInResult } from './ribbon/add-in-client';
export {
	setOfficeAddInPreferences,
	type OfficeAddInPreferences,
} from './ribbon/add-in-preferences';
export {
	setOfficeAddInCatalog,
	setOfficeAddInMarketplaceResolver,
	setOfficeAddInStorefront,
	type OfficeAddInCatalogEntry,
	type OfficeAddInMarketplaceResolver,
	type OfficeAddInOffer,
	type OfficeAddInStorefront,
} from './ribbon/add-in-settings';
export * from './presence';
export * from './smartart';
export * from './teams/index';
export * from './theme';
export * from './recovery-scheduler';
export { CONTRACT_REVISION, type Definer } from './registry';

/** Every ooxml-ui tag this package defines, in registration order. */
export const OFFICE_UI_TAGS = [
	'office-ui-icon',
	'office-ui-button',
	'office-ui-checkbox',
	'office-ui-switch',
	'office-ui-select',
	'office-ui-ribbon-group',
	'office-ui-ribbon-stack',
	'office-ui-menu-item',
	'office-ui-menu-button',
	'office-ui-menu-separator',
	'office-ui-context-menu',
	'office-ui-command-search',
	'office-ui-toolbar',
	'office-ui-dialog',
	'office-ui-status-bar',
	'office-ui-status-item',
	'office-ui-zoom-slider',
	'office-ui-tab-strip',
	'office-ui-task-pane',
	'office-ui-format-section',
	'office-ui-options-dialog',
	'office-ui-account',
	'office-ui-ribbon',
	'office-ui-ribbon-actions',
	'office-ui-find-bar',
	'office-ui-ruler',
	'office-ui-backstage',
	'office-ui-cloud-files',
	'office-ui-open-places',
	'office-ui-connected-services',
	'office-ui-print-preview',
	'office-ui-radio',
	'office-ui-search',
	'office-ui-ribbon-toggle',
	'office-ui-dialog-footer',
	'office-ui-toasts',
	'office-ui-read-only-banner',
	'office-ui-signature-status',
	'office-ui-message-bar',
	'office-ui-paste-options',
	'office-ui-title-bar',
	'office-ui-ribbon-section',
	'office-ui-gallery',
	'office-ui-comments-pane',
	'office-ui-chart-format-pane',
	'office-ui-symbol-picker',
	'office-ui-color-grid',
	'office-ui-color-custom',
	'office-ui-chart-picker',
	'office-ui-chart-data-sheet',
	'office-ui-progress-dialog',
	'office-ui-message-dialog',
	'office-ui-share-dialog',
	'office-ui-presence',
	'office-ui-smartart',
	'office-ui-smartart-picker',
	'office-ui-smartart-text-pane',
	...TEAMS_TAGS,
] as const;

/** The Draw tab's elements, defined on first use (see `registerInkElements`). */
export { registerInkElements } from './ink/register';

/**
 * The host's handwriting recognizer for Ink to Math in Word, Excel and PowerPoint and Word's Ink
 * Equation: set once, used by every product (see `PRIVACY.md`, "Ink to Math").
 */
export {
	inkMathRecognizer,
	onInkMathRecognizerChange,
	setInkMathRecognizer,
	type InkMathRecognizer,
	type InkMathStrokes,
} from './ink/math-recognizer';

/**
 * Install the theme tokens and define every element. Idempotent and safe to call from every
 * viewer binding; a no-op where there is no DOM (SSR).
 */
export function registerOfficeUi(options: { theme?: boolean } = {}): void {
	if (typeof window === 'undefined' || !window.customElements) return;
	if (options.theme !== false) installOfficeUiTheme();
	registerControls();
	defineChartFormatPane();
	defineChartDataSheet();
	definePresence();
	defineSmartArt();
	defineSmartArtPicker();
	defineSmartArtTextPane();
	registerTeams();
}
