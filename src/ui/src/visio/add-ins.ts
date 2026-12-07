import { openOfficeAddIns, type AddInDialogMode } from '../ribbon/add-in-dialog';
import { syncInstalledRibbonTabs } from '../ribbon/add-in-tabs';
import { translateRibbonText } from './ribbon-locale';
import { ribbonLocale } from './ribbon-localize';

export function openVisioAddIns(root: ShadowRoot, mode: AddInDialogMode): void {
	const ribbon = root.querySelector('office-ui-ribbon');
	const locale = ribbon ? ribbonLocale(ribbon) : 'en';
	void openOfficeAddIns(
		root,
		mode,
		(text) => translateRibbonText(locale, text),
		'visio',
		locale,
		undefined,
		syncInstalledRibbonTabs,
	);
}
