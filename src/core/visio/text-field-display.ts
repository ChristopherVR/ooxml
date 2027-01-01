import { visioFormulaCachedValue } from './formula';
import { visioFieldCase } from './text-field-case';
import {
	formatVisioValue,
	localizeVisioNumber,
	numericFieldPicture,
	visioDateLocale,
	visioDatePicture,
	visioDateText,
	visioResultUnit,
} from './value-format';
import { visioIsoDateSerial } from './date-cache';
import { systemDatePicture } from './text-field-system-date';
import { textFieldSourceKey } from './text-field-source';
import { sectionRows, type Cell, type Sheet } from './sheet';
import {
	evaluateVisioTextField,
	formatVisioFieldValue,
	visioDateSerial,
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
 * Text of a date by a `{{...}}` picture. Names (months, weekdays, am/pm) follow the language of the
 * field's own run. Undefined is a picture with parts, or names in a language, that are not known here.
 */
function pictureDateText(serial: number, picture: string, language?: string): string | undefined {
	const body = visioDatePicture(picture);
	if (!body) return undefined;
	const locale = visioDateLocale(body, language);
	const text = visioDateText(serial, body, locale);
	return text && !locale ? undefined : text;
}

/** The cell to write: what a formula gives, as Visio would save it, or the saved one for an area. */
function resultCell(result: VisioFieldValue, saved: Cell | undefined): Cell | undefined {
	if (result.kind === 'string') return undefined;
	if (result.kind === 'date') return { value: String(visioDateSerial(result.date)), unit: 'DATE' };
	if (result.unit === 'area' || result.unit === 'time') return saved;
	const unit = visioResultUnit(saved?.unit, result.unit);
	return { value: String(result.value), ...(unit && { unit }) };
}

/** The numbers, signs and places of words in a text, whatever its language: `-1.234,5 м` as `-1,234.5 m`. */
const numbersIn = (text: string) =>
	text
		.replace(/[\p{L}%]+/gu, 'u')
		.replace(/[\u2212(]/g, '-')
		.match(/[-u]|\d+/g)
		?.join();

/**
 * Display text of one `<fld>`: context functions (page, document, clock) are evaluated, other
 * values come from the Field row's cached Value. Unsupported formats keep the stored text, unless
 * it is `inherited` and the shape has a value of its `own`: then it shows the master's value.
 * `language` is the `Char.LangID` of the run the field stands in.
 */
export function textFieldDisplay(
	element: Element,
	sheet: Sheet,
	context: VisioFieldContext | undefined,
	language?: string,
	inherited = false,
	own = false,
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
	// The text Visio saved for this very number is in its language; after an edit, or in a shape with
	// a value or a unit of its own, it is out of date.
	const outdated = (text: string) =>
		(inherited && own) || !/\d/.test(text) || numbersIn(text) !== numbersIn(cached);
	if (picture.startsWith('{{')) {
		// Visio's timelines keep the serial day without the unit DATE: only the picture says it is a date.
		const plain = source?.kind === 'number' && source.unit === 'scalar';
		// DATETIME gives a time in days.
		const serial =
			source?.kind === 'date'
				? visioDateSerial(source.date)
				: plain || (source?.kind === 'number' && source.unit === 'time')
					? source.value
					: undefined;
		const text = serial === undefined ? undefined : pictureDateText(serial, picture, language);
		if (plain || text !== undefined) return { text: text ?? cached, ...result };
		// The same date in English, whose numbers tell whether the saved text is still that of the field.
		const english = source?.kind === 'date' && !evaluated && formatVisioFieldValue(source, picture);
		if (english && !outdated(english)) return { text: cached, ...result };
	}
	const local = (text: string | undefined) => text && localizeVisioNumber(text, context.locale);
	const calculated = () => {
		const cell = evaluated ? resultCell(evaluated, value) : value;
		// Unlike Shape Data, a field without a format shows nothing.
		if (!internal && !picture) return evaluated ? undefined : value && '';
		return (
			cell &&
			formatVisioValue(cell, internal ? `esc(${code})` : picture, {
				lengthUnit: context.lengthUnit,
				locale: context.locale,
				plain: inherited && own,
			})
		);
	};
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
			text = local(numericFieldPicture(source.value, Number(code), value?.unit, source.unit));
		if (source?.kind === 'date' && code !== undefined && !(inherited && Number(code) < 20))
			text = systemDatePicture(source.date, code, cached);
		const other = text === undefined && inherited ? calculated() : undefined;
		return {
			text: text ?? (other !== undefined && outdated(other) ? other : cached),
			...result,
		};
	}
	// The short date of the PC is only written here instead of a master's date.
	const pictured = picture !== '' && picture !== 'ddddd' && source?.kind === 'number';
	const written = inherited || pictured ? calculated() : undefined;
	if (written === undefined ? !evaluated && pictured : !outdated(written))
		return { text: cached, ...result };
	const general = source && formatVisioFieldValue(source, picture);
	const text = written ?? (source?.kind === 'number' ? local(general) : general);
	return { text: text ?? cached, ...result };
}
