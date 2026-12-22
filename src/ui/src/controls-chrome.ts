/**
 * The shared controls without the chart editing ones, for the products. `controls.ts` also exports
 * the chart Format pane and the Edit Data sheet, so an editor that imports a value from it downloads
 * both before any chart is edited. The products share this one module, rather than each control's own
 * file, because every other mix of files would split the package into more, smaller downloads.
 */
import { defineDialogFooter } from './dialog/dialog-footer';
import { defineToasts } from './notices/toasts';
import { definePasteOptions } from './notices/paste-options';
import { defineReadOnlyBanner } from './notices/read-only-banner';
import { defineSignatureStatus } from './notices/signature-status';
import { defineMessageBar } from './notices/message-bar';
import { defineRadio } from './form/radio';
import { defineRibbonToggle } from './ribbon/ribbon-toggle';
import { defineSearchField } from './form/search-field';
import { defineBackstage } from './chrome/backstage';
import { defineCloudFiles } from './files/cloud-files';
import { defineOpenPlaces } from './files/open-places';
import { defineConnectedServices } from './files/connected-services';
import { defineFindBar } from './chrome/find-bar';
import { defineCommentsPane } from './comments/comments-pane';
import { definePrintPreview } from './chrome/print-preview';
import { defineRibbon } from './ribbon/ribbon-tabs';
import { defineRibbonActions } from './ribbon/ribbon-actions';
import { defineRibbonSection } from './ribbon/ribbon-section';
import { defineGallery } from './ribbon/gallery';
import { defineRuler } from './chrome/ruler';
import { defineAccount } from './chrome/account';
import { defineButton } from './ribbon/button';
import { defineCheckbox } from './form/checkbox';
import { defineSwitch } from './form/switch';
import { defineDialog } from './dialog/dialog';
import { defineIcon } from './icon';
import { defineCommandSearch } from './menu/command-search';
import { defineContextMenu } from './menu/context-menu';
import { defineMenuSeparator } from './menu/menu-separator';
import { defineMenuButton } from './menu/menu-button';
import { defineMenuItem } from './menu/menu-item';
import { defineOptionsDialog } from './dialog/options-dialog';
import { defineRibbonGroup } from './ribbon/ribbon-group';
import { defineRibbonStack } from './ribbon/ribbon-stack';
import { defineToolbar } from './ribbon/ribbon-toolbar';
import { defineSelect } from './form/select';
import { defineStatusBar } from './chrome/status-bar';
import { defineStatusItem } from './chrome/status-item';
import { defineTabStrip } from './chrome/tab-strip';
import { defineTaskPane } from './chrome/task-pane';
import { defineFormatSection } from './chrome/format-section';
import { defineTitleBar } from './chrome/title-bar';
import { defineZoomSlider } from './form/zoom-slider';
import { defineSymbolPicker } from './form/symbol-picker';
import { defineColorGrid } from './form/color-grid';
import { defineColorCustom } from './form/color-custom';
import { defineChartPicker } from './dialog/chart-picker';
import { defineProgressDialog } from './dialog/progress-dialog';
import { defineMessageDialog } from './dialog/message-dialog';
import { defineShareDialog } from './dialog/share-dialog';

export {
	defineIcon,
	defineButton,
	defineCheckbox,
	defineSwitch,
	defineSelect,
	defineRibbonGroup,
	defineRibbonStack,
	defineMenuItem,
	defineMenuSeparator,
	defineMenuButton,
	defineContextMenu,
	defineCommandSearch,
	defineToolbar,
	defineDialog,
	defineStatusBar,
	defineStatusItem,
	defineZoomSlider,
	defineTabStrip,
	defineTaskPane,
	defineFormatSection,
	defineOptionsDialog,
	defineAccount,
	defineRibbon,
	defineRibbonActions,
	defineFindBar,
	defineRuler,
	defineBackstage,
	definePrintPreview,
	defineRadio,
	defineSearchField,
	defineRibbonToggle,
	defineDialogFooter,
	defineToasts,
	defineReadOnlyBanner,
	defineSignatureStatus,
	defineMessageBar,
	definePasteOptions,
	defineTitleBar,
	defineRibbonSection,
	defineGallery,
	defineCommentsPane,
	defineSymbolPicker,
	defineColorGrid,
	defineColorCustom,
	defineChartPicker,
	defineProgressDialog,
	defineMessageDialog,
	defineShareDialog,
	defineCloudFiles,
	defineOpenPlaces,
	defineConnectedServices,
};
export { commentInitials } from './comments/types';
export { pickOfficeSymbol } from './form/symbol-picker';
export {
	readOfficeProfile,
	sanitizeOfficeProfile,
	writeOfficeProfile,
} from './chrome/account-profile';
export {
	optionsLabels,
	optionText,
	personalizeSection,
	unavailableCategory,
	userInterfaceSection,
} from './dialog/options-categories';
export { attachKeyTips } from './keytips';
export { assignKeyTips, runKeyTips } from './ribbon/keytip-run';
export { createRibbonOverflow } from './ribbon/overflow';
export { attachRibbonGroupOverflow, type RibbonGroupOverflow } from './ribbon/group-overflow';
export { saveProgressLabel, saveProgressStepChanged } from './files/save-progress-label';

/**
 * The controls `registerControls` defines: every control of `ooxml-ui/controls` except the chart editing
 * ones (the Format pane and the Edit Data sheet), which bring the chart engine and its captions.
 * Each product defines those where it mounts them, when a chart is first edited.
 */
export const CHROME_DEFINERS = [
	defineIcon,
	defineButton,
	defineCheckbox,
	defineSwitch,
	defineSelect,
	defineRibbonGroup,
	defineRibbonStack,
	defineMenuItem,
	defineMenuSeparator,
	defineMenuButton,
	defineContextMenu,
	defineCommandSearch,
	defineToolbar,
	defineDialog,
	defineStatusBar,
	defineStatusItem,
	defineZoomSlider,
	defineTabStrip,
	defineTaskPane,
	defineFormatSection,
	defineOptionsDialog,
	defineAccount,
	defineRibbon,
	defineRibbonActions,
	defineFindBar,
	defineRuler,
	defineBackstage,
	definePrintPreview,
	defineRadio,
	defineSearchField,
	defineRibbonToggle,
	defineDialogFooter,
	defineToasts,
	defineReadOnlyBanner,
	defineSignatureStatus,
	defineMessageBar,
	definePasteOptions,
	defineTitleBar,
	defineRibbonSection,
	defineGallery,
	defineCommentsPane,
	defineSymbolPicker,
	defineColorGrid,
	defineColorCustom,
	defineChartPicker,
	defineProgressDialog,
	defineMessageDialog,
	defineShareDialog,
	defineCloudFiles,
	defineOpenPlaces,
	defineConnectedServices,
] as const;

/**
 * Defines every control of `ooxml-ui/controls` except `office-ui-chart-format-pane` and
 * `office-ui-chart-data-sheet`: call `defineChartFormatPane` and `defineChartDataSheet` before
 * mounting those (`registerOfficeUi` defines them too). Idempotent, SSR-safe (no-op without a DOM).
 */
export function registerControls(registry?: CustomElementRegistry): void {
	for (const define of CHROME_DEFINERS) define(registry);
}
