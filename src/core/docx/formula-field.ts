// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Word `=` formula field (ECMA-376 Part 1, 17.16.3): arithmetic, comparisons, and built-in
// scalar/list functions, and table references when the caller resolves them (formula-table.ts).
import { applyFieldFormat, parseFieldInstruction, type FieldFormatStep } from './field-format';
import { applyFieldTextCase } from './field-instruction';
import { cardinalWords } from './numbering-text';
import type { FormulaReadings, FormulaReferences } from './formula-table';

/** Formats a value with a Word `\#` number picture (`formatMergeNumber` of the mail merge). */
export type NumberPictureFormat = (value: number, picture: string) => string;

type Token =
	| { kind: 'num'; value: number }
	| { kind: 'id'; value: string }
	| { kind: 'op'; value: string }
	| { kind: 'punct'; value: '(' | ')' | ',' };

const MAX_DEPTH = 64;

function tokenize(expr: string): Token[] | undefined {
	const tokens: Token[] = [];
	let i = 0;
	while (i < expr.length) {
		const ch = expr[i]!;
		if (/\s/.test(ch)) {
			i++;
			continue;
		}
		if (ch === '(' || ch === ')' || ch === ',') {
			tokens.push({ kind: 'punct', value: ch });
			i++;
			continue;
		}
		if (
			(ch === '<' || ch === '>') &&
			(expr[i + 1] === '=' || (ch === '<' && expr[i + 1] === '>'))
		) {
			tokens.push({ kind: 'op', value: ch + expr[i + 1]! });
			i += 2;
			continue;
		}
		if ('+-*/^%=<>'.includes(ch)) {
			tokens.push({ kind: 'op', value: ch });
			i++;
			continue;
		}
		if (/[0-9.]/.test(ch)) {
			const start = i;
			let dot = ch === '.';
			i++;
			while (i < expr.length) {
				const c = expr[i]!;
				if (c >= '0' && c <= '9') i++;
				else if (c === '.' && !dot) {
					dot = true;
					i++;
				} else break;
			}
			const n = Number(expr.slice(start, i));
			if (!Number.isFinite(n)) return undefined;
			tokens.push({ kind: 'num', value: n });
			continue;
		}
		if (/[A-Za-z_]/.test(ch)) {
			const start = i;
			i++;
			while (i < expr.length && /[A-Za-z0-9_.:]/.test(expr[i]!)) i++;
			tokens.push({ kind: 'id', value: expr.slice(start, i).toUpperCase() });
			continue;
		}
		return undefined;
	}
	return tokens;
}

class ZeroDivideError extends Error {}

function evalFunction(name: string, args: number[]): number | undefined {
	switch (name) {
		case 'ABS':
			return args.length === 1 ? Math.abs(args[0]!) : undefined;
		case 'INT':
			return args.length === 1 ? Math.floor(args[0]!) : undefined;
		case 'SIGN':
			return args.length === 1 ? Math.sign(args[0]!) : undefined;
		case 'NOT':
			return args.length === 1 ? (args[0] === 0 ? 1 : 0) : undefined;
		case 'MOD': {
			if (args.length !== 2) return undefined;
			const [a, b] = [args[0]!, args[1]!];
			if (b === 0) throw new ZeroDivideError();
			return a - b * Math.floor(a / b);
		}
		case 'ROUND': {
			if (args.length !== 2) return undefined;
			const [value, digits] = [args[0]!, Math.trunc(args[1]!)];
			const factor = 10 ** digits;
			return (Math.sign(value) * Math.round(Math.abs(value) * factor + Number.EPSILON)) / factor;
		}
		case 'IF':
			return args.length === 3 ? (args[0] !== 0 ? args[1]! : args[2]!) : undefined;
		case 'AND':
			return args.length >= 1 ? (args.every((v) => v !== 0) ? 1 : 0) : undefined;
		case 'OR':
			return args.length >= 1 ? (args.some((v) => v !== 0) ? 1 : 0) : undefined;
		case 'SUM':
			return args.reduce((acc, v) => acc + v, 0);
		case 'PRODUCT':
			return args.length >= 1 ? args.reduce((acc, v) => acc * v, 1) : 0;
		case 'AVERAGE':
			if (args.length === 0) throw new ZeroDivideError();
			return args.reduce((acc, v) => acc + v, 0) / args.length;
		case 'COUNT':
			return args.length;
		case 'MIN':
			return args.length >= 1 ? Math.min(...args) : undefined;
		case 'MAX':
			return args.length >= 1 ? Math.max(...args) : undefined;
		default:
			return undefined;
	}
}

function evaluateTokens(
	tokens: Token[],
	references: FormulaReferences | undefined,
	seen: FormulaReadings,
): number | undefined {
	let pos = 0;
	let depth = 0;
	// Inside a function's arguments a name that is no reference is a syntax error, not a bookmark.
	let inCall = 0;
	const read = (name: string): number[] | undefined => {
		const before = seen.missing;
		const values = references?.(name, seen);
		if (inCall) seen.missing = before;
		return values;
	};
	const peek = (): Token | undefined => tokens[pos];
	const next = (): Token | undefined => tokens[pos++];

	const parseComparison = (): number | undefined => {
		let left = parseAdditive();
		if (left === undefined) return undefined;
		const t = peek();
		if (t?.kind === 'op' && ['=', '<>', '<', '<=', '>', '>='].includes(t.value)) {
			next();
			const right = parseAdditive();
			if (right === undefined) return undefined;
			switch (t.value) {
				case '=':
					left = left === right ? 1 : 0;
					break;
				case '<>':
					left = left !== right ? 1 : 0;
					break;
				case '<':
					left = left < right ? 1 : 0;
					break;
				case '<=':
					left = left <= right ? 1 : 0;
					break;
				case '>':
					left = left > right ? 1 : 0;
					break;
				case '>=':
					left = left >= right ? 1 : 0;
					break;
			}
		}
		return left;
	};

	const parseAdditive = (): number | undefined => {
		let left = parseMultiplicative();
		if (left === undefined) return undefined;
		while (peek()?.kind === 'op' && (peek()!.value === '+' || peek()!.value === '-')) {
			const op = next()!.value;
			const right = parseMultiplicative();
			if (right === undefined) return undefined;
			left = op === '+' ? left + right : left - right;
		}
		return left;
	};

	const parseMultiplicative = (): number | undefined => {
		let left = parsePower();
		if (left === undefined) return undefined;
		while (peek()?.kind === 'op' && (peek()!.value === '*' || peek()!.value === '/')) {
			const op = next()!.value;
			const right = parsePower();
			if (right === undefined) return undefined;
			if (op === '/') {
				if (right === 0) throw new ZeroDivideError();
				left = left / right;
			} else {
				left = left * right;
			}
		}
		return left;
	};

	const parsePower = (): number | undefined => {
		const base = parseUnary();
		if (base === undefined) return undefined;
		if (peek()?.kind === 'op' && peek()!.value === '^') {
			next();
			const exp = parsePower();
			if (exp === undefined) return undefined;
			const result = base ** exp;
			return Number.isFinite(result) ? result : undefined;
		}
		return base;
	};

	const parseUnary = (): number | undefined => {
		const t = peek();
		if (t?.kind === 'op' && (t.value === '+' || t.value === '-')) {
			next();
			const v = parseUnary();
			if (v === undefined) return undefined;
			return t.value === '-' ? -v : v;
		}
		let v = parsePrimary();
		if (v === undefined) return undefined;
		while (peek()?.kind === 'op' && peek()!.value === '%') {
			next();
			v = v / 100;
		}
		return v;
	};

	const parsePrimary = (): number | undefined => {
		if (++depth > MAX_DEPTH) return undefined;
		try {
			const t = next();
			if (!t) return undefined;
			if (t.kind === 'num') return t.value;
			if (t.kind === 'punct' && t.value === '(') {
				const inner = parseComparison();
				const close = next();
				if (inner === undefined || close?.kind !== 'punct' || close.value !== ')') return undefined;
				return inner;
			}
			if (t.kind === 'id') {
				if (t.value === 'TRUE') return 1;
				if (t.value === 'FALSE') return 0;
				if (peek()?.kind !== 'punct' || peek()!.value !== '(') {
					const values = read(t.value);
					return values?.length === 1 ? values[0] : undefined;
				}
				next();
				inCall++;
				const args: number[] = [];
				if (peek()?.kind !== 'punct' || peek()!.value !== ')') {
					while (true) {
						// A table reference standing alone as an argument gives all its numbers.
						const [here, ahead] = [peek(), tokens[pos + 1]];
						const list =
							here?.kind === 'id' && ahead?.kind === 'punct' && ahead.value !== '('
								? read(here.value)
								: undefined;
						if (list) {
							next();
							args.push(...list);
							if (peek()?.kind === 'punct' && peek()!.value === ',') {
								next();
								continue;
							}
							break;
						}
						const arg = parseComparison();
						if (arg === undefined) return undefined;
						args.push(arg);
						if (peek()?.kind === 'punct' && peek()!.value === ',') {
							next();
							continue;
						}
						break;
					}
				}
				inCall--;
				const close = next();
				if (close?.kind !== 'punct' || close.value !== ')') return undefined;
				return evalFunction(t.value, args);
			}
			return undefined;
		} finally {
			depth--;
		}
	};

	const result = parseComparison();
	if (result === undefined || pos !== tokens.length || !Number.isFinite(result)) return undefined;
	return result;
}

/** Splits `= expr [\* ...]` into its expression text and trailing field switches. */
function splitFormulaAndSwitches(instr: string): { expr: string; switches: string } | undefined {
	const trimmed = instr.trim();
	if (!trimmed.startsWith('=')) return undefined;
	const body = trimmed.slice(1);
	const switchIndex = body.search(/\\[A-Za-z*@#]/);
	if (switchIndex < 0) return { expr: body.trim(), switches: '' };
	return {
		expr: body.slice(0, switchIndex).trim(),
		switches: body.slice(switchIndex).trim(),
	};
}

export const ZERO_DIVIDE_ERROR = '!Zero Divide';
/** Word's error for a name that is no bookmark: the name in capitals (measured in Word 16). */
export const undefinedBookmarkError = (name: string) =>
	`!Undefined Bookmark, ${name.toUpperCase()}`;

/** Whether `text` is a formula's missing-bookmark error, which Word draws in bold. */
export const isUndefinedBookmarkError = (text: string) => text.startsWith('!Undefined Bookmark, ');

/**
 * A result without a `\#` picture in the number format of the cells it read, as Word 16.0.20625
 * shows it: a dollar sign gives `$#,##0.00;($#,##0.00)` (more decimals when the result has up to
 * four), digit grouping gives grouping. Other results are plain.
 */
function readNumberText(value: number, seen: FormulaReadings): string {
	if (!seen.currency && !seen.grouping) return String(value);
	const plain = String(Math.abs(value));
	if (/e/i.test(plain)) return String(value);
	const places = plain.split('.')[1]?.length ?? 0;
	const decimals = Math.max(seen.currency ? 2 : 0, places > 4 ? 2 : places);
	const [whole = '0', fraction] = Math.abs(value).toFixed(decimals).split('.');
	const grouped = seen.grouping || seen.currency ? whole.replace(/\B(?=(\d{3})+$)/g, ',') : whole;
	const number = fraction ? `${grouped}.${fraction}` : grouped;
	if (seen.currency) return value < 0 ? `($${number})` : `$${number}`;
	return value < 0 ? `-${number}` : number;
}

export const DOLLAR_TEXT_RANGE_ERROR = 'Error! Number cannot be represented in specified format.';

/** Word truncates the whole part and rounds the absolute cents without carrying them. */
function dollarText(value: number, formats: readonly FieldFormatStep[]): string {
	const whole = Math.trunc(value);
	let result = DOLLAR_TEXT_RANGE_ERROR;
	if (whole >= 0 && whole < 1_000_000) {
		const absolute = Math.abs(value);
		// Below half a cent the result is zero, including small values printed with an exponent.
		const fraction = absolute < 0.005 ? '' : (String(absolute).split('.')[1] ?? '');
		const [tens = '0', ones = '0', third = '0'] = fraction;
		const cents = (Number(tens + ones) + (third >= '5' ? 1 : 0)) % 100;
		result = `${cardinalWords(whole)} and ${String(cents).padStart(2, '0')}/100`;
	}
	for (const step of formats) {
		if (step.kind !== 'case') continue;
		// Word's Caps capitalizes both halves of a hyphenated number word.
		result =
			step.textCase === 'caps'
				? result
						.split('-')
						.map((word) => applyFieldTextCase(word, 'caps'))
						.join('-')
				: applyFieldTextCase(result, step.textCase);
	}
	return result;
}

/**
 * Evaluates a Word `=` formula field, with `references` for the table cells it may name. Returns
 * undefined for an expression naming cells it is not given, or bookmarks, so such a field keeps
 * its saved result. A `\#` number picture formats the value with `numberPicture`; without
 * one, such a field keeps its saved result too.
 */
export function formulaFieldResult(
	instr: string,
	references?: FormulaReferences,
	numberPicture?: NumberPictureFormat,
	language?: () => string | undefined,
): string | undefined {
	const parts = splitFormulaAndSwitches(instr);
	if (!parts || !parts.expr) return undefined;
	const format = parts.switches
		? parseFieldInstruction(`= ${parts.switches}`, {}, { numberPictures: true, dollarText: true })
				?.format
		: undefined;
	if (parts.switches && !format) return undefined;
	let lastNumber = (format?.steps.length ?? 0) - 1;
	while (lastNumber >= 0 && format?.steps[lastNumber]?.kind !== 'number') lastNumber--;
	const lastStep = format?.steps[lastNumber];
	const spellsDollars = lastStep?.kind === 'number' && lastStep.numFmt === 'dollarText';
	// Other locale-specific number words and mixed number formats with a later switch stay cached.
	if (spellsDollars) {
		const locale = language?.();
		if (locale && !/^en(?:-|$)/i.test(locale)) return undefined;
	} else {
		if (format?.steps.some((step) => step.kind === 'number' && step.numFmt === 'dollarText'))
			return undefined;
		if (format?.numberPicture !== undefined && !numberPicture) return undefined;
	}
	const tokens = tokenize(parts.expr);
	if (!tokens || tokens.length === 0) return undefined;
	const seen: FormulaReadings = {};
	try {
		const value = evaluateTokens(tokens, references, seen);
		if (value === undefined)
			return seen.missing === undefined ? undefined : undefinedBookmarkError(seen.missing);
		const normalized = Object.is(value, -0) ? 0 : Math.round(value * 1e12) / 1e12;
		// Word ignores the numeric picture when the last numeric switch is DollarText.
		if (spellsDollars && format) return dollarText(normalized, format.steps.slice(lastNumber + 1));
		const text =
			format?.numberPicture !== undefined && numberPicture
				? numberPicture(normalized, format.numberPicture)
				: format?.numberPicture === undefined
					? readNumberText(normalized, seen)
					: String(normalized);
		return format ? applyFieldFormat(text, format) : text;
	} catch (error) {
		if (error instanceof ZeroDivideError) return ZERO_DIVIDE_ERROR;
		return undefined;
	}
}
