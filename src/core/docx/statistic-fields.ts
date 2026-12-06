// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The fields an explicit update reads from the document and its host (ECMA-376 Part 1, 17.16.5):
// NUMWORDS and NUMCHARS (the main document's counts), SECTION (from the pagination), EDITTIME
// (`TotalTime` of the extended properties) and FILENAME (the name the host gives the file).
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
]);

/** What these fields read, each worked out once when first asked for. */
export interface StatisticFieldContext {
	model: DocumentModel;
	properties(): DocumentPropertySet;
	/** The section of the field, from the pagination. */
	section?: number | undefined;
	fileName?: string | undefined;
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

/** The result of a NUMWORDS, NUMCHARS, SECTION, EDITTIME or FILENAME field; undefined keeps it. */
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
	if (name === 'FILENAME') {
		const field = parseFieldInstruction(instr, { p: 'flag' });
		// `\p` asks for the path, which a browser does not know: the saved result stays.
		if (!field || field.switches.has('p') || !context.fileName) return undefined;
		return applyFieldFormat(context.fileName, field.format);
	}
	return undefined;
}
