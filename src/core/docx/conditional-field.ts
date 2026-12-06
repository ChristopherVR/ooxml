// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// IF field (ECMA-376 Part 1, 17.16.5.25): IF expr1 operator expr2 trueText [falseText], or
// IF expression trueText [falseText] without an operator.
import { applyFieldFormat, parseFieldInstruction, type ParsedField } from './field-format';

type ComparisonOp = '=' | '<>' | '<' | '<=' | '>' | '>=';

const OPS: ReadonlySet<string> = new Set<ComparisonOp>(['=', '<>', '<', '<=', '>', '>=']);

function isComparisonOp(op: string): op is ComparisonOp {
	return OPS.has(op);
}

function parseNumeric(text: string): number | undefined {
	const trimmed = text.trim();
	if (!trimmed) return undefined;
	const n = Number(trimmed);
	return Number.isFinite(n) ? n : undefined;
}

/** Word IF wildcard matching for `=` and `<>`: `*` matches any sequence, `?` matches one char. */
function wildcardMatch(text: string, pattern: string): boolean {
	const s = text.toLowerCase();
	const p = pattern.toLowerCase();
	let si = 0;
	let pi = 0;
	let star = -1;
	let match = 0;
	while (si < s.length) {
		if (pi < p.length && (p[pi] === '?' || p[pi] === s[si])) {
			si++;
			pi++;
		} else if (pi < p.length && p[pi] === '*') {
			star = pi++;
			match = si;
		} else if (star >= 0) {
			pi = star + 1;
			si = ++match;
		} else {
			return false;
		}
	}
	while (pi < p.length && p[pi] === '*') pi++;
	return pi === p.length;
}

export function compareFieldValues(left: string, op: string, right: string): boolean | undefined {
	if (!isComparisonOp(op)) return undefined;
	const ln = parseNumeric(left);
	const rn = parseNumeric(right);
	if (ln !== undefined && rn !== undefined) {
		switch (op) {
			case '=':
				return ln === rn;
			case '<>':
				return ln !== rn;
			case '<':
				return ln < rn;
			case '<=':
				return ln <= rn;
			case '>':
				return ln > rn;
			case '>=':
				return ln >= rn;
		}
	}
	if (op === '=') return wildcardMatch(left, right);
	if (op === '<>') return !wildcardMatch(left, right);
	const cmp = left.toLowerCase().localeCompare(right.toLowerCase());
	switch (op) {
		case '<':
			return cmp < 0;
		case '<=':
			return cmp <= 0;
		case '>':
			return cmp > 0;
		case '>=':
			return cmp >= 0;
	}
}

/**
 * Evaluates a Word `IF` field instruction. Returns undefined when the instruction has an
 * unsupported switch, missing operands, or an unrecognized operator so the saved result is kept.
 */
export function ifFieldResult(instr: string): string | undefined {
	const field = parseFieldInstruction(instr);
	if (field?.name !== 'IF') return undefined;
	return evaluateIfField(field);
}

/**
 * Resolves the operands and only the selected branch, so nested fields can be evaluated lazily.
 * Word 16 reads `IF expression trueText falseText` when the second argument is no operator: any
 * non-empty expression (spaces included) selects the true text, an empty one the false text, and
 * arguments after the false text are ignored. An unquoted expression, or a nested field's result,
 * that starts with a digit is Word's "Unknown op code" error, so the saved result is kept.
 */
export function evaluateIfField(
	field: ParsedField,
	resolve: (arg: string) => string = (arg) => arg,
): string | undefined {
	const [left, op, right, trueText, falseText] = field.args;
	if (left === undefined) return undefined;
	const branch = (test: boolean, yes = '', no = '') =>
		applyFieldFormat(test ? resolve(yes) : resolve(no), field.format);
	if (op === undefined || !isComparisonOp(op)) {
		const expression = resolve(left);
		if (!field.quoted.has(0) && /^\s*\d/.test(expression)) return undefined;
		return branch(expression !== '', op, right);
	}
	// Word reports a missing second operand; a missing true text gives an empty result.
	if (right === undefined || field.args.length > 5) return undefined;
	const test = compareFieldValues(resolve(left), op, resolve(right));
	return test === undefined ? undefined : branch(test, trueText, falseText);
}

/**
 * A COMPARE field (ECMA-376 Part 1, 17.16.5.9): `1` when its comparison holds, else `0`, with
 * IF's rules for numbers, text and the `*` and `?` wildcards. Undefined when it cannot be read.
 */
export function compareFieldResult(instr: string): string | undefined {
	const field = parseFieldInstruction(instr);
	if (field?.name !== 'COMPARE' || field.args.length !== 3) return undefined;
	const [left, op, right] = field.args as [string, string, string];
	const test = compareFieldValues(left, op, right);
	return test === undefined ? undefined : applyFieldFormat(test ? '1' : '0', field.format);
}

/** A QUOTE field (ECMA-376 Part 1, 17.16.5.51): its literal text, with the text formats applied. */
export function quoteFieldResult(instr: string): string | undefined {
	const field = parseFieldInstruction(instr);
	if (field?.name !== 'QUOTE' || !field.args.length) return undefined;
	return applyFieldFormat(field.args.join(' '), field.format);
}
