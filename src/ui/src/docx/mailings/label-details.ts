import type { LabelDimensionIssue, LabelDimensions, LabelSpec } from 'ooxml-core/docx/mail-merge';
import { labelled, numberInput, row, selectOf, textInput } from '../dialog-fields';
import { dialogSubmit, type MailingsDialog } from './dialog';
import type { MailingsLabel } from './strings';
import type { EditorLocale } from '../localization';
import { labelPreview, type LabelUnit } from './label-preview';

export interface LabelDetailsEngine {
	labelDimensionIssue(d: LabelDimensions): LabelDimensionIssue | null;
	labelDimensions(spec: LabelSpec, name?: string): LabelDimensions;
	customLabelSpec(d: LabelDimensions): LabelSpec;
	labelPageSizes: ReadonlyArray<readonly [id: string, width: number, height: number]>;
}

export const ISSUE_TEXT: Record<LabelDimensionIssue | 'duplicate', MailingsLabel> = {
	name: 'Type a label name.',
	duplicate: 'A custom label with this name already exists.',
	number: 'Type a number of zero or more for every measurement.',
	across: 'The number across must be a whole number from 1 to 15.',
	down: 'The number down must be a whole number from 1 to 50.',
	size: 'The label height and width must be greater than zero.',
	page: 'The page width and height must be greater than zero and at most 22 inches (55.88 cm).',
	pitch:
		'The horizontal pitch must be at least the label width, and the vertical pitch at least the label height.',
	fit: 'The margins, label size and number across or down values produce a page that is larger than the label page size.',
};

const PAGE_NAMES: Record<string, MailingsLabel> = {
	letter: 'Letter',
	legal: 'Legal',
	a4: 'A4',
	a5: 'A5',
};

/** Twips per unit, and the unit's step. */
const UNITS: Record<LabelUnit, { twips: number; step: number }> = {
	in: { twips: 1440, step: 0.01 },
	cm: { twips: 1440 / 2.54, step: 0.01 },
};

const MEASURES = [
	['topMargin', 'Top margin'],
	['sideMargin', 'Side margin'],
	['verticalPitch', 'Vertical pitch'],
	['horizontalPitch', 'Horizontal pitch'],
	['height', 'Label height'],
	['width', 'Label width'],
] as const satisfies ReadonlyArray<readonly [keyof LabelDimensions, MailingsLabel]>;

export interface LabelDetailsOptions {
	/** The dimensions to start from. */
	start: LabelDimensions;
	unit: LabelUnit;
	/** False shows a catalogue product: the values can be read but not changed. */
	editable: boolean;
	/** The names already taken by other custom labels, lower-cased. */
	taken: ReadonlySet<string>;
	save(spec: LabelSpec): void;
}

/**
 * Word's Label Details (New Label and Details): the label name, the margins, pitches and label
 * size, the number across and down and the page size, beside a preview of the sheet's top left
 * corner that follows the values. OK is refused, with Word's reason, until the labels fit the page.
 */
export function labelDetailsDialog(
	dialog: MailingsDialog,
	engine: LabelDetailsEngine,
	locale: EditorLocale,
	options: LabelDetailsOptions,
): void {
	const { t } = dialog;
	const { twips, step } = UNITS[options.unit];
	const suffix = ` (${t(options.unit)})`;
	const toUnit = (value: number) => String(Math.round((value / twips) * 100) / 100);
	const name = textInput();
	name.maxLength = 64;
	name.value = options.start.name;
	const inputs = new Map<keyof LabelDimensions, HTMLInputElement>();
	// A value shown rounded and left alone keeps its exact twips (2.625 in shows as 2.63).
	const exact = new Map<HTMLInputElement, [shown: string, twips: number]>();
	const measure = (key: keyof LabelDimensions, max: number) => {
		const input = numberInput(0, max, step);
		input.value = toUnit(options.start[key] as number);
		exact.set(input, [input.value, options.start[key] as number]);
		inputs.set(key, input);
		return input;
	};
	const pageMax = 31_680 / twips;
	const fields = MEASURES.map(([key, label]) => labelled(t(label) + suffix, measure(key, pageMax)));
	const across = numberInput(1, 15, 1);
	across.value = String(options.start.across);
	const down = numberInput(1, 50, 1);
	down.value = String(options.start.down);
	const pageSize = selectOf([
		...engine.labelPageSizes.map(([id]) => [id, t(PAGE_NAMES[id] ?? 'Custom size')] as const),
		['custom', t('Custom size')],
	]);
	const pageWidth = measure('pageWidth', pageMax);
	const pageHeight = measure('pageHeight', pageMax);
	const matchPage = () => {
		const width = Number(pageWidth.value) * twips;
		const height = Number(pageHeight.value) * twips;
		const size = engine.labelPageSizes.find(
			([, w, h]) => Math.abs(w - width) < 15 && Math.abs(h - height) < 15,
		);
		pageSize.value = size?.[0] ?? 'custom';
	};
	matchPage();
	pageSize.addEventListener('change', () => {
		const size = engine.labelPageSizes.find(([id]) => id === pageSize.value);
		if (!size) return;
		pageWidth.value = toUnit(size[1]);
		pageHeight.value = toUnit(size[2]);
		exact.set(pageWidth, [pageWidth.value, size[1]]);
		exact.set(pageHeight, [pageHeight.value, size[2]]);
		update();
	});
	const preview = document.createElement('div');
	preview.className = 'dve-label-preview';
	const message = document.createElement('p');
	message.className = 'dve-label-issue';
	message.setAttribute('role', 'alert');
	const read = (): LabelDimensions => {
		const value = (key: keyof LabelDimensions) => {
			const input = inputs.get(key)!;
			const [shown, original] = exact.get(input)!;
			if (input.value === shown) return original;
			return input.value.trim() === '' ? Number.NaN : Number(input.value) * twips;
		};
		return {
			name: name.value,
			topMargin: value('topMargin'),
			sideMargin: value('sideMargin'),
			verticalPitch: value('verticalPitch'),
			horizontalPitch: value('horizontalPitch'),
			height: value('height'),
			width: value('width'),
			across: across.value.trim() === '' ? Number.NaN : Number(across.value),
			down: down.value.trim() === '' ? Number.NaN : Number(down.value),
			pageWidth: value('pageWidth'),
			pageHeight: value('pageHeight'),
		};
	};
	const issue = (d: LabelDimensions) => {
		const found = engine.labelDimensionIssue(d);
		if (found) return found;
		return options.taken.has(d.name.trim().toLocaleLowerCase('en')) ? 'duplicate' : null;
	};
	let ok: HTMLButtonElement | undefined;
	const update = () => {
		const d = read();
		const problem = options.editable ? issue(d) : null;
		message.textContent = problem ? t(ISSUE_TEXT[problem]) : '';
		message.hidden = !problem;
		if (ok) ok.disabled = Boolean(problem);
		// The preview draws whatever can be drawn; values it cannot use leave the last picture.
		if (!problem || problem === 'name' || problem === 'duplicate' || problem === 'fit')
			preview.replaceChildren(labelPreview(d, t, options.unit));
	};
	const controls = [name, ...inputs.values(), across, down, pageSize];
	for (const control of controls) {
		control.disabled = !options.editable;
		control.addEventListener('input', () => {
			if (control === pageWidth || control === pageHeight) matchPage();
			update();
		});
	}
	const form = document.createElement('div');
	form.className = 'dve-label-details';
	const values = document.createElement('div');
	values.className = 'dve-label-values';
	values.append(
		labelled(t('Label name'), name),
		row(fields[0]!, fields[1]!),
		row(fields[2]!, fields[3]!),
		row(fields[4]!, fields[5]!),
		row(labelled(t('Number across'), across), labelled(t('Number down'), down)),
		labelled(t('Page size'), pageSize),
		row(
			labelled(t('Page width') + suffix, pageWidth),
			labelled(t('Page height') + suffix, pageHeight),
		),
	);
	form.append(preview, values);
	dialog.content.append(form, message);
	if (!options.editable) {
		const note = document.createElement('p');
		note.textContent = t(
			'Catalogue labels cannot be changed. Choose New Label to start a custom label from this one.',
		);
		dialog.content.append(note);
		dialog.actions();
	}
	if (options.editable)
		ok = dialogSubmit(dialog, locale, () => {
			const d = read();
			if (issue(d)) return update();
			dialog.close();
			options.save(engine.customLabelSpec(d));
		});
	update();
}
