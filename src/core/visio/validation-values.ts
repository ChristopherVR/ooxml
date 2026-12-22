import type { VisioFormulaUnit } from './formula';
import type { RuleShape } from './validation-scope';

/**
 * The values of a validation rule expression, and the three ways one ends without a value. What an
 * expression does with text, errors and unknown names was recorded from Visio 16 with
 * `scripts/office/visio/record-visio-validation-rules.ps1`; whatever was not seen there is
 * "unproven", and a rule that meets it is reported as not checked.
 */
export type RuleValue =
	| {
			kind: 'number';
			value: number;
			unit: VisioFormulaUnit;
			/** Written out as text by a text function: a plain number, not TRUE or a cell's. */
			plain?: boolean;
	  }
	/** `text` is undefined for text known only not to be blank. */
	| { kind: 'text'; text: string | undefined }
	| { kind: 'set'; shapes: readonly RuleShape[] };

/** Why a rule was not checked. */
export type VisioRuleSkipReason =
	/** The rule has no expression: an add-in checks it. */
	| 'code'
	/** The expression uses something whose result cannot be proven. */
	| 'unsupported'
	/** The check reached its work limit. */
	| 'limit';

export class RuleUnproven extends Error {
	constructor(
		readonly reason: VisioRuleSkipReason,
		/** The function, cell or construct at fault. */
		readonly detail?: string,
	) {
		super(detail ?? reason);
	}
}
/** An error value, which ISERROR and IFERROR catch. A filter or test that ends in one is false. */
export class RuleErrorValue extends Error {}

export const unproven = (detail: string): never => {
	throw new RuleUnproven('unsupported', detail.slice(0, 128));
};
export const errorValue = (): never => {
	throw new RuleErrorValue('error');
};

export const ruleNumber = (value: number, plain = false): RuleValue => ({
	kind: 'number',
	value,
	unit: 'scalar',
	...(plain ? { plain } : {}),
});
export const ruleBoolean = (value: boolean): RuleValue => ruleNumber(value ? 1 : 0);
export const ruleText = (text: string | undefined): RuleValue => ({ kind: 'text', text });

const DECIMAL = /^ *[+-]?\d{1,15}(?:\.\d{1,15})? *$/;
/** The number text stands for in a calculation, when Visio was seen to read it that way. */
function textNumber(text: string | undefined): number | undefined {
	if (text === undefined) return undefined;
	if (text === '') return 0;
	if (text === 'TRUE') return 1;
	if (text === 'FALSE') return 0;
	return DECIMAL.test(text) ? Number(text) : undefined;
}

/** Words that may stand for a value of their own; what Visio makes of them was not seen. */
const NAMED_VALUE =
	/\b(?:true|false|yes|no|on|off|inf\w*|nan|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|mon|tue|wed|thu|fri|sat|sun)\w*)\b/i;
/**
 * Compared text that holds no number counts as zero, so `"a"="b"` is true and `"abc"=1` is not
 * (`validation-rules-native.vsdx`). Only words of plain letters, as recorded: a digit or another
 * sign may start a number, a unit or a date.
 */
const comparedText = (value: RuleValue): RuleValue =>
	value.kind === 'text' &&
	value.text !== undefined &&
	/^[a-z][a-z ;/]*$/i.test(value.text) &&
	!NAMED_VALUE.test(value.text)
		? ruleNumber(0)
		: value;

/** An operand of a comparison or a calculation. Text becomes a number, as Visio does. */
export function operand(value: RuleValue): Extract<RuleValue, { kind: 'number' }> {
	if (value.kind === 'set') return unproven('a set of shapes used as a number');
	if (value.kind === 'text') {
		const number = textNumber(value.text);
		return number === undefined
			? unproven('text used as a number')
			: { kind: 'number', value: number, unit: 'scalar' };
	}
	if (value.unit === 'time' || value.unit === 'area') return unproven(`a value of ${value.unit}`);
	return value;
}

/**
 * Whether a value counts as true. Text counts as its number, or TRUE and FALSE; empty text is an
 * error.
 */
export function truth(value: RuleValue): boolean {
	if (value.kind === 'text' && value.text === '') return errorValue();
	const { value: number } = operand(value);
	if (number === 0) return false;
	return Math.abs(number) < 1e-6 ? unproven('a value close to zero') : true;
}

/** Visio compares the numbers alone, without their units, and takes nearly equal ones as equal. */
export function compare(operator: string, left: RuleValue, right: RuleValue): boolean {
	const a = operand(comparedText(left)).value,
		b = operand(comparedText(right)).value;
	const distance = Math.abs(a - b);
	// 1e-11 was equal and 1e-9 was not; between those, and around them, nothing is claimed.
	const equal = distance <= 1e-12;
	if (!equal && distance < 1e-6) return unproven('nearly equal values');
	if (operator === '=') return equal;
	if (operator === '<>') return !equal;
	if (operator === '<=') return equal || a < b;
	if (operator === '>=') return equal || a > b;
	if (distance > 0 && equal) return unproven('nearly equal values');
	if (operator === '<') return a < b;
	if (operator === '>') return a > b;
	return unproven(`the operator ${operator}`);
}

/** What a text function reads: a plain whole number is written out. */
export function textOperand(value: RuleValue): string | undefined {
	if (value.kind === 'text') return value.text;
	if (
		value.kind === 'number' &&
		value.plain &&
		value.unit === 'scalar' &&
		Number.isInteger(value.value) &&
		Math.abs(value.value) < 1e9
	)
		return String(value.value);
	return unproven('a value used as text');
}
