import { visioFormulaCachedValue } from './formula';
import { visioFieldCase } from './text-field-case';
import { numericFieldPicture } from './text-field-numeric';
import { visioIsoDateSerial } from './date-cache';
import { systemDatePicture } from './text-field-system-date';
import { textFieldSourceKey } from './text-field-source';
import { sectionRows, type Sheet } from './sheet';
import {
	evaluateVisioTextField,
	formatVisioFieldValue,
	visioSerialDate,
	type VisioFieldContext,
	type VisioFieldValue,
} from './text-fields';

/** The cached Value of a Field row, typed by its unit. */
function cachedValue(
	value: string | undefined,
	unit: string | undefined,
): VisioFieldValue | undefined {
	if (value === undefined) return undefined;
	if (unit === 'STR') return { kind: 'string', text: value };
	if (unit === 'DATE') {
		const date = visioSerialDate(visioIsoDateSerial(value) ?? Number(value));
		return date ? { kind: 'date', date } : undefined;
	}
	try {
		const cached = visioFormulaCachedValue(value, unit);
		return { kind: 'number', value: cached.value, unit: cached.unit };
	} catch {
		return undefined;
	}
}

/**
 * Text of a date saved as a plain number: Visio's timelines keep the serial day without the unit
 * DATE, and only the `{{...}}` picture says that it is a date. Visio rounds it to the second and
 * shows nothing for days before 30 December 1899 or from 31 December 9999 on. Names (months,
 * weekdays, am/pm) are only written for English text; undefined keeps the stored text.
 */
function plainDateText(value: number, picture: string, sheet: Sheet): string | undefined {
	if (value < 0 || value >= 2_958_465) return '';
	const languages = sectionRows(sheet, 'Character').map((row) => row.cells.get('LangID')?.value);
	if (
		/MMM|ddd|EEE|[tp]/i.test(picture) &&
		(!languages.length || languages.some((id) => !id?.startsWith('en')))
	)
		return undefined;
	const date = visioSerialDate(Math.round(value * 86_400) / 86_400)!;
	return formatVisioFieldValue({ kind: 'date', date }, picture);
}

/**
 * Display text of one `<fld>`: context functions (page, document, clock) are evaluated, other
 * values come from the Field row's cached Value. Unsupported formats keep the stored text.
 */
export function textFieldDisplay(
	element: Element,
	sheet: Sheet,
	context: VisioFieldContext | undefined,
): {
	text: string;
	cached: string;
	formula?: string;
	index?: string;
	format?: string;
	sourceKey?: string;
} {
	const cached = element.textContent ?? '';
	const index = element.getAttribute('IX') ?? '0';
	const row = sectionRows(sheet, 'Field').find((candidate) => candidate.index === index);
	const value = row?.cells.get('Value'),
		format = row?.cells.get('Format');
	const formula = value?.formula && value.formula !== 'Inh' ? value.formula : undefined;
	const sourceKey = row ? textFieldSourceKey(row.cells) : undefined;
	// Visio's General picture (FIELDPICTURE(0)) is the empty format an edit passes back.
	const internal = /^\s*FIELDPICTURE\s*\((?:\s*(\d+)\s*\)\s*$)?/i.exec(format?.formula ?? '');
	const code = internal?.[1];
	const result = {
		cached,
		...(formula ? { formula } : {}),
		...(sourceKey !== undefined
			? { index, format: code === '0' ? '' : (format?.value ?? ''), sourceKey }
			: {}),
	};
	if (!row || !context) return { text: cached, ...result };
	const picture = format?.value ?? '';
	const evaluated = formula ? evaluateVisioTextField(formula, context) : undefined;
	const source = evaluated ?? cachedValue(value?.value, value?.unit);
	if (source?.kind === 'number' && source.unit === 'scalar' && picture.startsWith('{{'))
		return { text: plainDateText(source.value, picture, sheet) ?? cached, ...result };
	// Native inherited fields keep the master's <fld> placeholder while overriding the
	// instance's cached Value. Native string pictures include normal/lower/upper case.
	// Other internal pictures still require explicit support before replacing stored text.
	if (internal) {
		let text = cached;
		if (source?.kind === 'string') {
			if (code === '0' || code === '37') text = source.text;
			else if (code === '38' || code === '39') text = visioFieldCase(source.text, code === '39');
		}
		if (source?.kind === 'number' && code !== undefined)
			text = numericFieldPicture(source, Number(code), value?.unit) ?? cached;
		if (source?.kind === 'date' && code !== undefined)
			text = systemDatePicture(source.date, code, cached) ?? cached;
		return { text, ...result };
	}
	const text = source ? formatVisioFieldValue(source, picture) : undefined;
	return { text: text ?? cached, ...result };
}
