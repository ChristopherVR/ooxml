import { formatDatePicture } from '../../text/date-picture';
import { wordFieldDateOptions } from '../field-date';
import { compareFieldValues, evaluateIfField } from '../conditional-field';
import { applyFieldFormat, parseFieldInstruction, type FieldFormat } from '../field-format';
import { fieldName } from '../field-runs';
import type { MailMergeData, MailMergeValue } from './data-source';
import type { MergeHooks } from './merge-hooks';
export type { MergeFieldEvent, MergeHooks } from './merge-hooks';
import { formatMergeNumber } from './number-picture';
import type { MailMergeFieldMapping } from './settings';
import { mailMergeFieldMap } from './authoring';
import { addressSwitches, greetingSwitches, renderMailingField } from './native-fields';
import { MERGE_SWITCHES } from './merge-field-column';
export { mergeFieldColumn } from './merge-field-column';

const PROMPT_SWITCHES = { d: 'arg', o: 'flag' } as const;
const MERGE_FIELDS = new Set([
	'MERGEFIELD',
	'NEXT',
	'NEXTIF',
	'SKIPIF',
	'MERGEREC',
	'MERGESEQ',
	'ASK',
	'FILLIN',
	'ADDRESSBLOCK',
	'GREETINGLINE',
]);
const UNSUPPORTED_FIELDS = new Set(['MERGEBARCODE']);

export type MailMergeIssueCode =
	| 'no-recipients'
	| 'unknown-field'
	| 'invalid-instruction'
	| 'unsupported-field'
	| 'record-advance-disabled'
	| 'invalid-record-rule-location';

type FieldIssueCode = Exclude<MailMergeIssueCode, 'no-recipients'>;

export type MailMergeIssue =
	| { code: 'no-recipients' }
	| {
			code: FieldIssueCode;
			/** Position in the filtered and sorted list, one-based. */
			recordNumber: number;
			blockId: string;
			field: string;
	  };

export interface MailMergeOptions {
	/**
	 * The locale of `\@` date pictures. Without it, each field names months and weekdays in its
	 * result run's language (`w:lang`), as Word does, and in en-US when the run names none.
	 */
	locale?: string;
	/** Set to false for output addressed to the starting recipient alone. */
	allowRecordAdvance?: boolean;
	/** Overrides the mappings read from the template. */
	fieldMappings?: readonly MailMergeFieldMapping[];
	/** Uses the field's default when the callback is absent or returns undefined. */
	answerPrompt?: (request: MailMergePrompt) => string | undefined;
}

export interface MailMergePrompt {
	/** Identifies a prompt instance across deterministic runs of the same template and recipient list. */
	id: string;
	kind: 'ASK' | 'FILLIN';
	recordNumber: number;
	text: string;
	defaultAnswer: string;
	once: boolean;
}

export interface FieldResult {
	text: string;
	charFormat?: true;
	/** Replace the field by its result even when the merge keeps fields (`MergeHooks.keepFields`). */
	unlink?: true;
}

function textOf(value: MailMergeValue): string {
	if (value instanceof Date) return Number.isFinite(value.getTime()) ? value.toISOString() : '';
	if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
	return String(value ?? '');
}

function dateOf(value: MailMergeValue): Date | undefined {
	if (value instanceof Date) return value;
	if (typeof value !== 'string') return undefined;
	const text = value.trim();
	const dateOnly = /^\d{4}-\d{2}-\d{2}$/.test(text);
	const timeOnly = /^\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?$/.test(text);
	const isoTime = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(Z|[+-]\d{2}:\d{2})?$/i.exec(
		text,
	);
	if (dateOnly) return new Date(`${text}T00:00:00Z`);
	if (timeOnly) return new Date(`1970-01-01T${text}Z`);
	if (isoTime) return new Date(isoTime[1] ? text : `${text}Z`);
	const us = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(text);
	if (us)
		return new Date(`${us[3]}-${us[1]?.padStart(2, '0')}-${us[2]?.padStart(2, '0')}T00:00:00Z`);
	return undefined;
}

const NUMBER = /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[-+]?\d+)?$/i;

function validDate(value: MailMergeValue): Date | undefined {
	const date = dateOf(value);
	return date && Number.isFinite(date.getTime()) ? date : undefined;
}

function validNumber(text: string): number | undefined {
	const number = Number(text);
	return NUMBER.test(text.trim()) && Number.isFinite(number) ? number : undefined;
}

function formatMergeValue(value: MailMergeValue, format: FieldFormat, locale: string): string {
	let text = textOf(value);
	if (format.datePicture !== undefined) {
		const date = validDate(value);
		if (date)
			text = formatDatePicture(date, format.datePicture, {
				...wordFieldDateOptions(locale),
				utc: true,
			});
	} else if (format.numberPicture !== undefined) {
		const number = validNumber(text);
		if (number !== undefined) text = formatMergeNumber(number, format.numberPicture);
	}
	return applyFieldFormat(text, format);
}

/** Why a non-empty value is written as it is rather than through the field's picture switch. */
function pictureMismatch(value: MailMergeValue, format: FieldFormat): string | undefined {
	if (!textOf(value)) return undefined;
	if (format.datePicture !== undefined)
		return validDate(value) ? undefined : 'not a date, so the \\@ picture was not applied';
	if (format.numberPicture !== undefined && validNumber(textOf(value)) === undefined)
		return 'not a number, so the \\# picture was not applied';
	return undefined;
}

/** Character substitution used for vertical East Asian address text. */
function verticalText(text: string): string {
	return text.replace(/[0-9A-Za-z\-－ー]/g, (char) => {
		if (/\d/.test(char)) return '〇一二三四五六七八九'.charAt(Number(char));
		if (/^[A-Za-z]$/.test(char)) return String.fromCharCode(char.charCodeAt(0) + 0xfee0);
		return '︱';
	});
}

export function isMergeField(name: string): boolean {
	return MERGE_FIELDS.has(name) || UNSUPPORTED_FIELDS.has(name);
}

/** State belonging to one output copy of the template. */
export class MergeFields {
	index: number;
	skipped = false;
	readonly issues: MailMergeIssue[] = [];
	private readonly fields: ReadonlySet<string>;
	private readonly mappings: ReadonlyMap<string, string>;
	private readonly answers = new Map<string, string>();

	constructor(
		private readonly data: MailMergeData,
		start: number,
		private readonly sequence: number,
		private readonly options: MailMergeOptions,
		readonly hooks: MergeHooks = {},
	) {
		this.index = start;
		const fields = data.fields ?? [...new Set(data.records.flatMap(Object.keys))];
		this.fields = new Set(fields);
		this.mappings = mailMergeFieldMap(fields, options.fieldMappings);
	}

	issue(code: FieldIssueCode, blockId: string, field: string, reason?: string): undefined {
		this.issues.push({ code, recordNumber: this.index + 1, blockId, field });
		if (code === 'invalid-instruction' || code === 'unsupported-field')
			this.hooks.observe?.({
				blockId,
				name: field,
				status: code === 'invalid-instruction' ? 'invalid' : 'unsupported',
				...(reason && { reason }),
			});
		return undefined;
	}

	get exhausted(): boolean {
		return this.index >= this.data.records.length;
	}

	evaluate(input: {
		instruction: string;
		blockId: string;
		cached: string;
		allowRecordRules: boolean;
		nestedMerge: boolean;
		tablesInCode?: readonly string[];
		position: string;
		/** The result run's language, for `\@` pictures when the options name no locale. */
		language?: string | undefined;
		resolve: (arg: string) => string;
	}): FieldResult | undefined {
		const { instruction, blockId, cached, allowRecordRules, nestedMerge, tablesInCode, resolve } =
			input;
		const name = fieldName(instruction);
		const issue = (code: FieldIssueCode, field = name) => this.issue(code, blockId, field);
		if (UNSUPPORTED_FIELDS.has(name))
			return this.issue(
				'unsupported-field',
				blockId,
				name,
				`${name} fields are not supported, so the field keeps its result`,
			);
		if (nestedMerge && !MERGE_FIELDS.has(name) && name !== 'IF')
			return this.issue(
				'unsupported-field',
				blockId,
				name,
				`a ${name} field holding merge fields is not evaluated, so it keeps its result`,
			);
		const isPrompt = name === 'ASK' || name === 'FILLIN';
		const isRef = name === 'REF';
		if (
			!MERGE_FIELDS.has(name) &&
			!isRef &&
			!(name === 'IF' && (nestedMerge || tablesInCode?.length))
		)
			return undefined;
		const native = name === 'ADDRESSBLOCK' || name === 'GREETINGLINE';
		const own =
			name === 'MERGEFIELD'
				? MERGE_SWITCHES
				: isPrompt
					? PROMPT_SWITCHES
					: name === 'ADDRESSBLOCK'
						? addressSwitches
						: name === 'GREETINGLINE'
							? greetingSwitches
							: {};
		const field = parseFieldInstruction(instruction, own, { numberPictures: true });
		if (!field) return isRef ? undefined : issue('invalid-instruction');
		const [first, second, third] = field.args;
		const format = (value: MailMergeValue) =>
			formatMergeValue(value, field.format, this.options.locale ?? input.language ?? 'en-US');
		const result = (text: string): FieldResult => ({
			text,
			...(field.format.charFormat && { charFormat: true }),
		});
		if (native) {
			const record = this.data.records[this.index];
			if (!record) return result('');
			const text = renderMailingField(
				field,
				instruction,
				(name) => {
					const column = this.mappings.get(name.toLowerCase());
					return column && Object.hasOwn(record, column)
						? textOf(record[column] ?? null).trim()
						: '';
				},
				resolve,
			);
			return text === undefined ? issue('invalid-instruction') : result(format(text));
		}
		if (name === 'MERGEFIELD') {
			const before = field.switches.get('b');
			const after = field.switches.get('f');
			if (!first || field.args.length !== 1 || before === true || after === true)
				return issue('invalid-instruction');
			const lookup = resolve(first);
			const column = field.switches.has('m')
				? (this.mappings.get(lookup.toLowerCase()) ?? lookup)
				: lookup;
			const hooks = this.hooks;
			const record = hooks.record ? hooks.record(blockId) : this.data.records[this.index];
			const known = hooks.record ? Object.hasOwn(record ?? {}, column) : this.fields.has(column);
			if (!known) {
				issue('unknown-field', column);
				hooks.observe?.({ blockId, name: column, status: 'missing' });
				if (hooks.missing === 'keep')
					return hooks.keepFields && !hooks.unlink?.(cached, blockId)
						? undefined
						: { text: cached, ...(hooks.keepFields && { unlink: true as const }) };
			}
			const value = record && Object.hasOwn(record, column) ? (record[column] ?? null) : null;
			if (known) {
				const reason = pictureMismatch(value, field.format);
				hooks.observe?.({ blockId, name: column, status: 'filled', ...(reason && { reason }) });
			}
			const text = textOf(value) ? format(value) : '';
			const merged = result(
				text
					? `${before === undefined ? '' : resolve(before)}${field.switches.has('v') ? verticalText(text) : text}${after === undefined ? '' : resolve(after)}`
					: '',
			);
			return hooks.unlink?.(merged.text, blockId) ? { ...merged, unlink: true } : merged;
		}
		if (isPrompt) {
			const fallback = field.switches.get('d');
			if (
				first === undefined ||
				field.args.length !== (name === 'ASK' ? 2 : 1) ||
				fallback === true
			)
				return issue('invalid-instruction');
			if (!this.data.records[this.index]) return result('');
			const defaultAnswer = fallback === undefined ? cached : resolve(fallback);
			const once = field.switches.has('o');
			const recordNumber = this.index + 1;
			const answer =
				this.options.answerPrompt?.({
					id: JSON.stringify([input.position, blockId, once ? 0 : recordNumber]),
					kind: name,
					recordNumber,
					text: resolve(name === 'ASK' ? (second ?? '') : first),
					defaultAnswer,
					once,
				}) ?? defaultAnswer;
			if (name === 'FILLIN') return result(format(answer));
			this.answers.set(resolve(first).toLowerCase(), answer);
			return result('');
		}
		if (isRef) {
			const answer =
				first && field.args.length === 1 ? this.answers.get(first.toLowerCase()) : undefined;
			return answer === undefined ? undefined : result(format(answer));
		}
		if (name === 'IF') {
			if (tablesInCode?.some((mark) => !field.args.slice(3, 5).some((arg) => arg.includes(mark))))
				return this.issue(
					'unsupported-field',
					blockId,
					name,
					'an IF table is outside its result branches, so the field keeps its result',
				);
			const text = evaluateIfField(field, resolve);
			return text === undefined ? issue('invalid-instruction') : result(text);
		}
		if (name === 'MERGEREC' || name === 'MERGESEQ') {
			if (field.args.length) return issue('invalid-instruction');
			if (name === 'MERGEREC' && !this.data.records[this.index]) return result('');
			return result(format(name === 'MERGEREC' ? this.index + 1 : this.sequence));
		}
		if (!allowRecordRules) return issue('invalid-record-rule-location');
		const matches =
			name === 'NEXT'
				? field.args.length
					? undefined
					: true
				: first !== undefined &&
					  second !== undefined &&
					  third !== undefined &&
					  field.args.length === 3
					? compareFieldValues(resolve(first), second, resolve(third))
					: undefined;
		if (matches === undefined) return issue('invalid-instruction');
		if (matches && this.index < this.data.records.length) {
			if (name === 'SKIPIF') this.skipped = true;
			else if (this.options.allowRecordAdvance === false) issue('record-advance-disabled');
			else this.index++;
		}
		return result('');
	}
}
