import type { Translator } from '../i18n/translator';
import { loadForCommand, loadOnDemand } from '../on-demand-loader';
import type { RibbonControlId } from '../render/customization';
import type { RecordTarget } from '../render/ribbon-record-commands';

const TITLES: Partial<Record<RibbonControlId, string>> = {
	'record.camera.cameo': 'pptx.record.cameo',
	'record.manage.clear': 'pptx.record.clearTimings',
	'record.manage.reset': 'pptx.record.resetToCameo',
};

/** Handled by the shared Record tab from every binding. */
export function runRecordRibbonAction(
	host: HTMLElement,
	id: RibbonControlId,
	target: () => RecordTarget | undefined,
	t: Translator,
): void {
	const title = TITLES[id];
	if (!title || !target()) return;
	void loadForCommand(loadOnDemand, { host, title: t(title), translate: t }).then((code) => {
		if (!code || !host.isConnected) return;
		if (id === 'record.manage.clear') code.clearRecording(host, target, t);
		else if (id === 'record.camera.cameo' || id === 'record.manage.reset')
			code.openRecordDialog(host, id, target, t);
	});
}
