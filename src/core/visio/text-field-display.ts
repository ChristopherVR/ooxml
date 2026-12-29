import { visioFormulaCachedValue } from './formula';
import { visioFieldCase } from './text-field-case';
import { numericFieldPicture } from './text-field-numeric';
import { ownFieldText } from './text-field-own-value';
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

/** The runs of equal letters in a picture that the date formatter writes as Visio does. */
const DATE_TOKENS = /^(?:yyyy|yy|M{1,4}|d{1,4}|HH?|hh?|mm?|ss?|tt)$/;

/**
 * Text of a date saved as a plain number: Visio's timelines keep the serial day without the unit
 * DATE, and only the `{{...}}` picture says that it is a date. Visio rounds it to the second and
 * shows nothing for days before 30 December 1899 or after 31 December 4095. Names (months,
 * weekdays, am/pm) follow the language of the field's own run and are only written for English;
 * undefined keeps the stored text, also for a picture with other letters, quotes or parts.
 */
function plainDateText(value: number, picture: string, language = ''): string | undefined {
	const body = /^\{\{([^{}'"\\]+)\}\}$/.exec(picture)?.[1]?.replaceAll('am/pm', 'tt');
	if (!body?.match(/([A-Za-z])\1*/g)?.every((run) => DATE_TOKENS.test(run))) return undefined;
	if (value < 0 || value >= 802_075) return '';
	// Visio 16 saves the tag (`en-US`), older files and this editor the Windows number (1033).
	const english = /^en(-|$)/i.test(language) || (Number(language) & 0x3ff) === 9;
	if (!english && /MMM|ddd|tt/.test(body)) return undefined;
	const date = visioSerialDate(Math.round(value * 86_400) / 86_400)!;
	return formatVisioFieldValue({ kind: 'date', date }, picture);
}

/**
 * Display text of one `<fld>`: context functions (page, document, clock) are evaluated, other
 * values come from the Field row's cached Value. Unsupported formats keep the stored text, unless
 * it is `inherited`: then it shows the master's value, not the one of the shape.
 * `language` is the `Char.LangID` of the run the field stands in.
 */
export function textFieldDisplay(
	element: Element,
	sheet: Sheet,
	context: VisioFieldContext | undefined,
	language?: string,
	inherited = false,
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
	const internal = /^\s*FIELDPICTURE\s*\((?:\s*(\d+)\s*\)\s*$)?/i.exec(
		(format?.formula === 'Inh' ? format.inheritedFormula : format?.formula) ?? '',
	);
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
	// `ddddd` is the short date of the PC, which is only written here instead of a master's date.
	const date = inherited && picture === 'ddddd' ? '{{M/d/yyyy}}' : picture;
	if (source?.kind === 'number' && source.unit === 'scalar' && date.startsWith('{{'))
		return { text: plainDateText(source.value, date, language) ?? cached, ...result };
	const calculated = () =>
		value && !evaluated
			? ownFieldText(value, internal ? `esc(${code})` : picture, context.lengthUnit, inherited)
			: undefined;
	// Native inherited fields keep the master's <fld> placeholder while overriding the
	// instance's cached Value. Native string pictures include normal/lower/upper case.
	// Other internal pictures still require explicit support before replacing stored text.
	if (internal) {
		let text: string | undefined;
		if (source?.kind === 'string') {
			if (code === '0' || code === '37') text = source.text;
			else if (code === '38' || code === '39') text = visioFieldCase(source.text, code === '39');
		}
		if (source?.kind === 'number' && code !== undefined)
			text = numericFieldPicture(source, Number(code), value?.unit);
		if (source?.kind === 'date' && code !== undefined)
			text =
				inherited && Number(code) < 20
					? formatVisioFieldValue(
							source,
							source.date.getTime() % 86_400_000 ? '{{M/d/yyyy h:mm:ss tt}}' : '',
						)
					: systemDatePicture(source.date, code, cached);
		return { text: text ?? (inherited ? calculated() : undefined) ?? cached, ...result };
	}
	const pictured = picture !== '' && source?.kind === 'number';
	const own = inherited || pictured ? calculated() : undefined;
	if (own === undefined && !evaluated && pictured) return { text: cached, ...result };
	// The text Visio saved for this very number is in its language; after an edit it is out of date.
	const digits = (text: string) => text.replace(/\D/g, '');
	if (own !== undefined && !inherited && digits(own) === digits(cached))
		return { text: cached, ...result };
	const text = own ?? (source && formatVisioFieldValue(source, picture));
	return { text: text ?? cached, ...result };
}
