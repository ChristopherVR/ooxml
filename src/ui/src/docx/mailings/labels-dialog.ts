import type { LabelOptions, LabelSpec } from 'ooxml-core/docx/mail-merge';
import { dialogButton, labelled, numberInput, row, selectOf, textInput } from '../dialog-fields';
import type { EditorLocale } from '../localization';
import type { MailingsDialog } from './dialog';
import { labelDetailsDialog, type LabelDetailsEngine } from './label-details';
import { readCustomLabels, writeCustomLabels } from './label-store';
import type { MailingsLabel } from './strings';

export interface LabelsEngine extends LabelDetailsEngine {
	labelVendors: readonly string[];
	searchLabels(query: string, vendor?: string): LabelSpec[];
	parseCustomLabels(value: unknown): LabelSpec[];
	CUSTOM_LABEL_VENDOR: string;
}

export interface LabelsDialogContext {
	locale: EditorLocale;
	/** Opens a dialog over this one (Label Details). */
	nested(title: MailingsLabel, build: (dialog: MailingsDialog) => void): void;
}

/** "2.63 in × 1 in" on a Letter sheet, "63.5 mm × 38.1 mm" on a metric one. */
export function labelSize(spec: LabelSpec): string {
	const inches = spec.pageWidth === 12_240;
	const value = (twips: number) =>
		inches
			? `${Math.round((twips / 1440) * 100) / 100} in`
			: `${Math.round((twips / 1440) * 254) / 10} mm`;
	return `${value(spec.width)} × ${value(spec.height)}`;
}

function textarea(): HTMLTextAreaElement {
	const input = document.createElement('textarea');
	input.rows = 3;
	input.maxLength = 4096;
	return input;
}

const lower = (name: string) => name.trim().toLocaleLowerCase('en');

/**
 * Word's Labels and Label Options: a vendor, a product found by number, the label text and a full
 * page or single label. New Label and Details open Label Details; custom labels are listed under
 * their own vendor and kept on this device.
 */
export function labelsDialog(
	dialog: MailingsDialog,
	engine: LabelsEngine,
	merge: boolean,
	apply: (options: LabelOptions) => void,
	context: LabelsDialogContext,
): void {
	const { t } = dialog;
	const custom = engine.CUSTOM_LABEL_VENDOR;
	const vendor = selectOf([
		...engine.labelVendors.map((value) => [value, value] as const),
		[custom, t('Custom labels')],
	]);
	const search = textInput();
	search.maxLength = 32;
	search.type = 'search';
	const product = selectOf([]);
	product.size = 6;
	const text = textarea();
	const mode = selectOf([
		['page', t('Full page of the same label')],
		['single', t('Single label')],
	]);
	const sheetRow = numberInput(1, 10, 1);
	const column = numberInput(1, 3, 1);
	const location = row(labelled(t('Label row'), sheetRow), labelled(t('Label column'), column));
	const details = dialogButton(t('Details...'));
	const newLabel = dialogButton(t('New Label...'));
	const remove = dialogButton(t('Delete label'));
	const productActions = document.createElement('div');
	productActions.className = 'dve-mailings-pager';
	productActions.append(details, newLabel, remove);
	let listed: LabelSpec[] = [];
	const customLabels = () => readCustomLabels(engine.parseCustomLabels);
	const selected = () =>
		listed.find((option) => option.product === product.value && option.vendor === vendor.value);
	const output = dialogButton(t(merge ? 'Create merge template' : 'New Document'), true);
	const valid = () =>
		Boolean(selected()) &&
		(merge ||
			location.hidden ||
			(sheetRow.checkValidity() &&
				column.checkValidity() &&
				sheetRow.value !== '' &&
				column.value !== ''));
	const position = () => {
		const spec = selected();
		if (spec) {
			sheetRow.max = String(spec.rows);
			column.max = String(spec.columns);
			sheetRow.value = column.value = '1';
		}
		output.disabled = !valid();
		details.disabled = !spec;
		remove.disabled = spec?.vendor !== custom;
	};
	const products = (choose?: string) => {
		if (vendor.value === custom) {
			const term = lower(search.value);
			listed = customLabels().filter((spec) => !term || lower(spec.product).includes(term));
		} else listed = engine.searchLabels(search.value, vendor.value);
		product.replaceChildren(
			...listed.map(
				(spec) =>
					new Option(
						`${spec.product} (${spec.columns} × ${spec.rows}, ${labelSize(spec)})`,
						spec.product,
					),
			),
		);
		if (!listed.length) {
			const none = new Option(t('No matching products'), '');
			none.disabled = true;
			product.append(none);
		} else {
			const index = choose ? listed.findIndex((spec) => spec.product === choose) : 0;
			product.selectedIndex = Math.max(0, index);
		}
		position();
	};
	const openDetails = (start: LabelSpec, kind: 'new' | 'details') => {
		const editing = kind === 'details' && start.vendor === custom ? start.product : undefined;
		const editable = kind === 'new' || editing !== undefined;
		const taken = new Set(
			customLabels()
				.map(({ product: name }) => lower(name))
				.filter((name) => editing === undefined || name !== lower(editing)),
		);
		context.nested('Label Details', (nested) =>
			labelDetailsDialog(nested, engine, context.locale, {
				start: engine.labelDimensions(start, kind === 'new' ? '' : start.product),
				unit: context.locale === 'en' ? 'in' : 'cm',
				editable,
				taken,
				save: (spec) => {
					const kept = customLabels().filter(
						({ product: name }) => editing === undefined || lower(name) !== lower(editing),
					);
					writeCustomLabels([...kept, spec]);
					vendor.value = custom;
					search.value = '';
					products(spec.product);
					product.focus();
				},
			}),
		);
	};
	details.addEventListener('click', () => {
		const spec = selected();
		if (spec) openDetails(spec, 'details');
	});
	newLabel.addEventListener('click', () => {
		const start = selected() ?? engine.searchLabels('', engine.labelVendors[0])[0];
		if (start) openDetails(start, 'new');
	});
	remove.addEventListener('click', () => {
		const spec = selected();
		if (spec?.vendor !== custom) return;
		writeCustomLabels(
			customLabels().filter(({ product: name }) => lower(name) !== lower(spec.product)),
		);
		products();
		product.focus();
	});
	vendor.addEventListener('change', () => products());
	search.addEventListener('input', () => products());
	product.addEventListener('change', position);
	dialog.content.append(
		labelled(t('Label vendor'), vendor),
		labelled(t('Find a product number'), search),
		labelled(t('Product number'), product),
		productActions,
	);
	if (!merge) {
		location.hidden = true;
		dialog.content.append(
			labelled(t('Label text'), text),
			labelled(t('Label output'), mode),
			location,
		);
	}
	products();
	mode.addEventListener('change', () => {
		location.hidden = mode.value !== 'single';
		output.disabled = !valid();
	});
	for (const input of [sheetRow, column])
		input.addEventListener('input', () => (output.disabled = !valid()));
	output.addEventListener('click', () => {
		const spec = selected();
		if (!spec || !valid()) return;
		dialog.close();
		apply({
			product: spec.product,
			vendor: spec.vendor,
			...(spec.vendor === custom && { spec }),
			...(!merge && { text: text.value }),
			...(!merge &&
				mode.value === 'single' && {
					single: { row: sheetRow.valueAsNumber, column: column.valueAsNumber },
				}),
		});
	});
	dialog.actions(output);
}
