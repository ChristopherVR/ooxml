import { toText } from '../coerce';
import type { CallContext } from '../context';
import { MAX_CELL_TEXT } from '../operators';
import { chargeText, ERR, fail, isError, Matrix, type Scalar, type Value } from '../values';
import { optBool, optNum, scalar, spec, str } from './helpers';
import { TEXT_REGEX_FUNCTIONS } from './text-regex';
import type { FunctionSpec } from './types';

const C = 'Text';

function delimitersOf(ctx: CallContext, value: Value | undefined): string[] {
	if (value === undefined || value === null) return [];
	return ctx
		.toMatrix(value)
		.flat()
		.map((v) => {
			if (isError(v)) fail(v);
			return toText(v);
		});
}

/** Positions of non-overlapping delimiters, in the requested search direction. */
function occurrences(
	text: string,
	delimiters: string[],
	insensitive: boolean,
	fromEnd = false,
): { at: number; length: number }[] {
	const hay = insensitive ? text.toLowerCase() : text;
	const needles = delimiters.map((d) => (insensitive ? d.toLowerCase() : d));
	const out: { at: number; length: number }[] = [];
	let cursor = fromEnd ? hay.length : 0;
	while (true) {
		let best: { at: number; length: number } | undefined;
		for (const n of needles) {
			if (n === '' || (fromEnd && n.length > cursor)) continue;
			const at = fromEnd ? hay.lastIndexOf(n, cursor - n.length) : hay.indexOf(n, cursor);
			if (
				at >= 0 &&
				(!best ||
					(fromEnd ? at > best.at : at < best.at) ||
					(at === best.at && n.length > best.length))
			) {
				best = { at, length: n.length };
			}
		}
		if (!best) break;
		out.push(best);
		cursor = fromEnd ? best.at : best.at + best.length;
	}
	return out;
}

function textAround(args: Value[], ctx: CallContext, before: boolean): Value {
	const text = str(args[0]);
	const delimiters = delimitersOf(ctx, args[1]);
	const instance = Math.trunc(optNum(args, 2, 1));
	const insensitive = optNum(args, 3, 0) === 1;
	const matchEnd = optBool(args, 4, false);
	const notFound = args.length > 5 ? (scalar(args[5]) ?? ERR.NA) : ERR.NA;
	if (instance === 0 || Math.abs(instance) > text.length + 1) fail(ERR.VALUE);
	if (delimiters.length === 0 || delimiters.every((d) => d === '')) {
		return before ? (instance > 0 ? '' : text) : instance > 0 ? text : '';
	}
	const fromEnd = instance < 0;
	const found = occurrences(text, delimiters, insensitive, fromEnd);
	if (matchEnd) found.push({ at: fromEnd ? 0 : text.length, length: 0 });
	const hit = found[Math.abs(instance) - 1];
	if (!hit) return notFound;
	return before ? text.slice(0, hit.at) : text.slice(hit.at + hit.length);
}

function splitText(
	text: string,
	delimiters: string[],
	insensitive: boolean,
	ignoreEmpty: boolean,
): string[] {
	if (delimiters.length === 0) return [text];
	const parts: string[] = [];
	let last = 0;
	for (const hit of occurrences(text, delimiters, insensitive)) {
		parts.push(text.slice(last, hit.at));
		last = hit.at + hit.length;
	}
	parts.push(text.slice(last));
	return ignoreEmpty ? parts.filter((p) => p !== '') : parts;
}

function valueToText(value: Scalar, strict: boolean): string {
	if (isError(value)) return value.error;
	if (typeof value === 'string') return strict ? `"${value.replace(/"/g, '""')}"` : value;
	return toText(value);
}

export const TEXT_EXTRA_FUNCTIONS: FunctionSpec[] = [
	...TEXT_REGEX_FUNCTIONS,
	spec(
		'TEXTBEFORE',
		C,
		'TEXTBEFORE(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])',
		'The text before a delimiter.',
		2,
		6,
		(args, ctx) => textAround(args, ctx, true),
		['value', 'any', 'value'],
	),
	spec(
		'TEXTAFTER',
		C,
		'TEXTAFTER(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])',
		'The text after a delimiter.',
		2,
		6,
		(args, ctx) => textAround(args, ctx, false),
		['value', 'any', 'value'],
	),
	spec(
		'TEXTSPLIT',
		C,
		'TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with])',
		'Splits text into an array.',
		2,
		6,
		(args, ctx) => {
			const text = str(ctx.toScalar(args[0] ?? null));
			const colDelims = delimitersOf(ctx, args[1]);
			const rowDelims = delimitersOf(ctx, args[2]);
			const ignoreEmpty =
				args.length > 3 && args[3] !== null && Boolean(scalar(ctx.toScalar(args[3] ?? null)));
			const insensitive = args.length > 4 && optNum([ctx.toScalar(args[4] ?? null)], 0, 0) === 1;
			const pad: Scalar = args.length > 5 ? ctx.toScalar(args[5] ?? null) : ERR.NA;
			if (colDelims.length === 0 && rowDelims.length === 0) fail(ERR.VALUE);
			const rows = splitText(text, rowDelims, insensitive, ignoreEmpty).map((line) =>
				splitText(line, colDelims, insensitive, ignoreEmpty),
			);
			const width = rows.reduce((w, r) => Math.max(w, r.length), 0);
			return new Matrix(rows.map((r) => Array.from({ length: width }, (_, i) => r[i] ?? pad)));
		},
		['any'],
	),
	spec('VALUETOTEXT', C, 'VALUETOTEXT(value, [format])', 'Text for any value.', 1, 2, (args) =>
		valueToText(scalar(args[0]), optNum(args, 1, 0) === 1),
	),
	spec(
		'ARRAYTOTEXT',
		C,
		'ARRAYTOTEXT(array, [format])',
		'Text for an array.',
		1,
		2,
		(args, ctx) => {
			const strict = args.length > 1 && optNum([ctx.toScalar(args[1] ?? null)], 0, 0) === 1;
			const m = ctx.toMatrix(args[0] ?? null);
			const text = strict
				? `{${m.data.map((row) => row.map((v) => valueToText(v, true)).join(',')).join(';')}}`
				: m
						.flat()
						.map((v) => valueToText(v, false))
						.join(', ');
			// Longer than a cell holds is #CALC!, as CONCAT and TEXTJOIN report it.
			return text.length > MAX_CELL_TEXT ? fail(ERR.CALC) : chargeText(text);
		},
		['any'],
	),
];
