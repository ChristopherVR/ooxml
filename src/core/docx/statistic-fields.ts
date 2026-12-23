// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The fields an explicit update reads from the document and its host (ECMA-376 Part 1, 17.16.5):
// NUMWORDS and NUMCHARS (the main document's counts), SECTION (from the pagination), EDITTIME
// (`TotalTime` of the extended properties), FILENAME (the name the host gives the file), TEMPLATE
// (the name the package records), and USERNAME and USERINITIALS (the text the field gives, or the
// host's user name).
import { fieldStatistics } from './document-stats';
import { applyFieldFormat, parseFieldInstruction } from './field-format';
import type { NumberPictureFormat } from './formula-field';
import type { DocumentModel } from './model';
import type { DocumentPropertySet } from '../opc/properties/types';

/** The names `statisticFieldResult` evaluates. */
export const STATISTIC_FIELD_NAMES: ReadonlySet<string> = new Set([
	'NUMWORDS',
	'NUMCHARS',
	'SECTION',
	'EDITTIME',
	'FILENAME',
	'TEMPLATE',
	'USERNAME',
	'USERINITIALS',
]);

/** What these fields read, each worked out once when first asked for. */
export interface StatisticFieldContext {
	model: DocumentModel;
	properties(): DocumentPropertySet;
	/** The section of the field, from the pagination. */
	section?: number | undefined;
	fileName?: string | undefined;
	/** The name of the person at the editor, if the host gave one. */
	userName?: string | undefined;
	numberPicture?: NumberPictureFormat | undefined;
}

const statistics = new WeakMap<DocumentModel, ReturnType<typeof fieldStatistics>>();

/** `value` with the field's `\#` picture and `\*` formats; undefined when a picture has no formatter. */
function formatted(instr: string, value: number, context: StatisticFieldContext) {
	const field = parseFieldInstruction(instr, { p: 'flag' }, { numberPictures: true });
	if (!field) return undefined;
	let text = String(value);
	if (field.format.numberPicture !== undefined) {
		if (!context.numberPicture) return undefined;
		text = context.numberPicture(value, field.format.numberPicture);
	}
	return applyFieldFormat(text, field.format);
}

/** The result of a field of `STATISTIC_FIELD_NAMES`; undefined keeps the saved one. */
export function statisticFieldResult(
	name: string,
	instr: string,
	context: StatisticFieldContext,
): string | undefined {
	if (name === 'NUMWORDS' || name === 'NUMCHARS') {
		let counts = statistics.get(context.model);
		if (!counts) statistics.set(context.model, (counts = fieldStatistics(context.model)));
		return formatted(instr, name === 'NUMWORDS' ? counts.words : counts.characters, context);
	}
	if (name === 'SECTION')
		return context.section === undefined ? undefined : formatted(instr, context.section, context);
	if (name === 'EDITTIME') {
		const minutes = context.properties().app?.totalTime;
		return minutes === undefined ? undefined : formatted(instr, minutes, context);
	}
	if (name === 'FILENAME' || name === 'TEMPLATE') {
		const field = parseFieldInstruction(instr, { p: 'flag' });
		const file = name === 'FILENAME' ? context.fileName : context.properties().app?.template;
		// `\p` asks for the path, which a browser does not know: the saved result stays.
		if (!field || field.switches.has('p') || !file) return undefined;
		return applyFieldFormat(file, field.format);
	}
	if (name === 'USERNAME' || name === 'USERINITIALS') {
		const field = parseFieldInstruction(instr);
		if (!field || field.args.length > 1) return undefined;
		// The initials are a setting of their own in Word, which a name alone does not give.
		const text = field.args[0] || (name === 'USERNAME' ? context.userName : undefined);
		return text ? applyFieldFormat(text, field.format) : undefined;
	}
	return undefined;
}
