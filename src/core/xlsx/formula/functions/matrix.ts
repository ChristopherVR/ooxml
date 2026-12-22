import type { CallContext } from '../context';
import { chargeWork, ERR, fail, isError, Matrix, type Value } from '../values';
import { int, spec } from './helpers';
import type { FunctionSpec } from './types';

const C = 'Math & Trig';
/** Work units of one multiply-add of MMULT, and of one of elimination (measured, in ns). */
const MULTIPLY_ADD_WORK = 1;
const ELIMINATION_WORK = 2.5;

/** A numeric matrix; text, blanks and logicals are #VALUE!. */
function numbers(ctx: CallContext, value: Value | undefined): number[][] {
	return ctx.toMatrix(value ?? null).data.map((row) =>
		row.map((v) => {
			if (isError(v)) fail(v);
			if (typeof v !== 'number') fail(ERR.VALUE);
			return v;
		}),
	);
}

function square(m: number[][], invert: boolean): number {
	const n = m.length;
	// Elimination is cubic: charged up front, before any of it runs. A determinant updates the part
	// below and right of each pivot only, which adds up to a third of the cells an inverse updates.
	chargeWork(((n * n * n) / (invert ? 1 : 3)) * ELIMINATION_WORK);
	if (n === 0 || m.some((row) => row.length !== n)) fail(ERR.VALUE);
	return n;
}

/**
 * Gaussian elimination with partial pivoting; returns the determinant and, optionally, the inverse.
 * The inverse is built in place: a column of the input is not read again once its pivot is done, so
 * it holds the inverse's column of the row that gave the pivot.
 */
export function eliminate(
	input: number[][],
	invert: boolean,
): { det: number; inverse?: number[][] } {
	const n = square(input, invert);
	const a = input.map((row) => [...row]);
	/** The input row each row came from. */
	const from = Array.from({ length: n }, (_, i) => i);
	let det = 1;
	for (let col = 0; col < n; col++) {
		let pivot = col;
		for (let r = col + 1; r < n; r++) {
			if (Math.abs(a[r]?.[col] ?? 0) > Math.abs(a[pivot]?.[col] ?? 0)) pivot = r;
		}
		const p = a[pivot]?.[col] ?? 0;
		if (Math.abs(p) < 1e-300) return { det: 0 };
		if (pivot !== col) {
			[a[pivot], a[col]] = [a[col] as number[], a[pivot] as number[]];
			[from[pivot], from[col]] = [from[col] as number, from[pivot] as number];
			det = -det;
		}
		det *= p;
		const row = a[col] as number[];
		row[col] = 1;
		const first = invert ? 0 : col + 1;
		for (let j = first; j < n; j++) row[j] = (row[j] as number) / p;
		for (let r = invert ? 0 : col + 1; r < n; r++) {
			if (r === col) continue;
			const target = a[r] as number[];
			const factor = target[col] as number;
			if (factor === 0) continue;
			target[col] = 0;
			for (let j = first; j < n; j++)
				target[j] = (target[j] as number) - factor * (row[j] as number);
		}
	}
	if (!invert) return { det };
	const inverse = a.map((row) => {
		const line = Array<number>(n);
		for (let k = 0; k < n; k++) line[from[k] as number] = row[k] as number;
		return line;
	});
	return { det, inverse };
}

export const MATRIX_FUNCTIONS: FunctionSpec[] = [
	spec(
		'MMULT',
		C,
		'MMULT(array1, array2)',
		'The matrix product of two arrays.',
		2,
		2,
		(args, ctx) => {
			const a = numbers(ctx, args[0]);
			const b = numbers(ctx, args[1]);
			const inner = a[0]?.length ?? 0;
			if (inner !== b.length) fail(ERR.VALUE);
			const cols = b[0]?.length ?? 0;
			chargeWork(a.length * cols * inner * MULTIPLY_ADD_WORK);
			// Rows of `a` and columns of `b` laid out flat, so the inner loop reads both in order.
			const left = Float64Array.from(a.flat());
			const right = new Float64Array(cols * inner);
			for (let k = 0; k < inner; k++) {
				const line = b[k] as number[];
				for (let c = 0; c < cols; c++) right[c * inner + k] = line[c] as number;
			}
			return Matrix.build(a.length, cols, (r, c) => {
				let total = 0;
				const ra = r * inner;
				const cb = c * inner;
				for (let k = 0; k < inner; k++)
					total += (left[ra + k] as number) * (right[cb + k] as number);
				return total;
			});
		},
		['any'],
	),
	spec(
		'MDETERM',
		C,
		'MDETERM(array)',
		'The determinant of a square matrix.',
		1,
		1,
		(args, ctx) => eliminate(numbers(ctx, args[0]), false).det,
		['any'],
	),
	spec(
		'MINVERSE',
		C,
		'MINVERSE(array)',
		'The inverse of a square matrix.',
		1,
		1,
		(args, ctx) => {
			const { det, inverse } = eliminate(numbers(ctx, args[0]), true);
			if (det === 0 || !inverse) fail(ERR.NUM);
			return new Matrix(inverse);
		},
		['any'],
	),
	spec('MUNIT', C, 'MUNIT(dimension)', 'The identity matrix.', 1, 1, (args) => {
		const n = int(args[0]);
		if (n < 1) fail(ERR.VALUE);
		return Matrix.build(n, n, (r, c) => (r === c ? 1 : 0));
	}),
];
