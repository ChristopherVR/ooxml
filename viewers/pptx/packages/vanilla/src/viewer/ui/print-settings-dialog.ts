import { DEFAULT_PRINT_SETTINGS, openDialogDraft, submitDialogDraft } from 'ooxml-ui/pptx';
import type { PrintSettings } from 'ooxml-ui/pptx';

import type { PrintOptions } from '../export/export-print';
import type { Translator } from '../i18n';
import { createEl } from '../render';
import { appendDialogActions, appendDialogRefusal } from './dialog-footer';
import { createInspectorSelect } from './inspector/controls-extra';
import { appendCheckRow, createParityDialogShell } from './parity-dialog-shell';
import type { RegionSet } from './region-set';

export function openPrintSettingsDialog(
	doc: Document,
	t: Translator,
	slideCount: number,
	onPrint: (options: PrintOptions) => void,
	/**
	 * File > Options > Advanced > Print seed (`resolveDefaultPrintSettings`).
	 * `undefined` (Options > "Use the most recently used print settings") leaves
	 * `printWhat`/`colorMode`/`frameSlides` at their hardcoded defaults below.
	 */
	defaultSettings?: Partial<PrintOptions>,
	/** The viewer's dialog regions: a host can replace the body (`dialog.print`). */
	regions?: RegionSet,
): void {
	const shell = createParityDialogShell(
		doc,
		t,
		t('pptx.print.title'),
		regions && { regions, region: 'dialog.print' },
	);
	if (shell.replaced) {
		return;
	}
	const customization = regions?.support?.getResolved();
	const seed = openDialogDraft(customization, 'print', {
		...DEFAULT_PRINT_SETTINGS,
		...defaultSettings,
		slideRange: 'all',
		orientation: 'landscape',
		customRangeFrom: 1,
		customRangeTo: slideCount,
		// Options > Advanced > "Print scale to fit"; no dialog control of its
		// own (PowerPoint keeps this an Options default, not a per-job choice).
		scaleToFit: defaultSettings?.scaleToFit ?? true,
	});
	const selectRow = (
		label: string,
		entries: readonly (readonly [string, string])[],
	): HTMLSelectElement => {
		const row = createEl(doc, 'label', 'pptxv-parity-select');
		const caption = createEl(doc, 'span');
		caption.textContent = label;
		const select = createInspectorSelect(doc);
		for (const [value, text] of entries) {
			const option = doc.createElement('option');
			option.value = value;
			option.textContent = text;
			select.appendChild(option);
		}
		row.append(caption, select);
		shell.body.appendChild(row);
		return select;
	};
	const range = selectRow(t('pptx.print.slideRange'), [
		['all', t('pptx.print.allSlides')],
		['current', t('pptx.print.currentSlide')],
		['custom', t('pptx.print.customRange')],
	]);
	const custom = createEl(doc, 'div', 'pptxv-parity-range');
	range.value = seed.slideRange;
	custom.hidden = seed.slideRange !== 'custom';
	const from = doc.createElement('input');
	from.type = 'number';
	from.min = '1';
	from.max = String(slideCount);
	from.value = String(seed.customRangeFrom);
	const to = doc.createElement('input');
	to.type = 'number';
	to.min = '1';
	to.max = String(slideCount);
	to.value = String(seed.customRangeTo);
	custom.append(from, doc.createTextNode(t('pptx.slideShow.to')), to);
	shell.body.appendChild(custom);
	range.addEventListener('change', () => {
		custom.hidden = range.value !== 'custom';
	});
	const what = selectRow(t('pptx.print.printWhat'), [
		['slides', t('pptx.print.fullPageSlides')],
		['notes', t('pptx.print.notesPages')],
		['handouts', t('pptx.print.handouts')],
		['outline', t('pptx.print.outline')],
	]);
	what.value = seed.printWhat;
	const orientation = selectRow(t('pptx.print.orientation'), [
		['landscape', t('pptx.print.landscape')],
		['portrait', t('pptx.print.portrait')],
	]);
	const color = selectRow(t('pptx.print.colorMode'), [
		['color', t('pptx.print.color')],
		['grayscale', t('pptx.print.grayscale')],
		['blackAndWhite', t('pptx.print.blackAndWhite')],
	]);
	orientation.value = seed.orientation;
	color.value = seed.colorMode;
	const frame = appendCheckRow(doc, shell.body, t('pptx.print.frameSlides'), seed.frameSlides);
	const showRefusal = appendDialogRefusal(doc, shell.body);
	appendDialogActions(doc, shell.footer, [
		{ id: 'cancel', label: t('pptx.common.cancel'), run: shell.close },
		{
			id: 'print',
			label: t('pptx.print.title'),
			variant: 'primary',
			icon: 'print',
			run: () => {
				const draft: PrintSettings = {
					...seed,
					slideRange: range.value as PrintSettings['slideRange'],
					customRangeFrom: Number(from.value),
					customRangeTo: Number(to.value),
					printWhat: what.value as PrintSettings['printWhat'],
					orientation: orientation.value as PrintSettings['orientation'],
					colorMode: color.value as PrintSettings['colorMode'],
					frameSlides: frame.checked,
				};
				const submission = submitDialogDraft(customization, 'print', draft, t);
				if (submission.status === 'invalid') {
					showRefusal(submission.message);
					return;
				}
				if (submission.status === 'apply') {
					onPrint(submission.draft);
				}
				shell.close();
			},
		},
	]);
}
