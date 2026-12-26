import { rangeSize } from '../../address';
import type { CallContext } from '../context';
import { parseNumberText } from '../text-number';
import {
	chargeArrayCells,
	chargeWork,
	ERR,
	fail,
	isError,
	Matrix,
	RefValue,
	type Scalar,
	type Value,
} from '../values';

type Schedule = RefValue | Matrix;

function length(input: Schedule) {
	if (input instanceof Matrix) return input.rows * input.cols;
	return input.areas.reduce((size, area) => size + rangeSize(area.range), 0);
}

/** A reference blank occupies a slot with value zero, at its linear offset in the area. */
function schedule(ctx: CallContext, input: Schedule, dates: boolean) {
	const positions: number[] = [];
	const values: number[] = [];
	let invalidDate = false;
	function add(position: number, raw: Scalar) {
		chargeWork(1);
		if (isError(raw)) fail(raw);
		const parsed =
			typeof raw === 'number'
				? raw
				: input instanceof RefValue && typeof raw === 'string'
					? parseNumberText(raw)
					: undefined;
		if (parsed === undefined) fail(ERR.VALUE);
		if (!Number.isFinite(parsed)) fail(ERR.NUM);
		const value = dates ? Math.floor(parsed) : parsed;
		if (dates && value < 0) invalidDate = true;
		if (!value) return;
		chargeArrayCells(2);
		positions.push(position);
		values.push(value);
	}
	if (input instanceof Matrix) {
		for (let row = 0; row < input.rows; row++)
			for (let col = 0; col < input.cols; col++) add(row * input.cols + col, input.get(row, col));
	} else {
		let base = 0;
		for (const { sheet, range } of input.areas) {
			const width = range.end.col - range.start.col + 1;
			ctx.frame.host.forEachStored(sheet, range, (value, row, col) => {
				if (value !== null)
					add(base + (row - range.start.row) * width + col - range.start.col, value);
			});
			base += rangeSize(range);
		}
	}
	return { positions, values, invalidDate };
}

export function xirrFlows(ctx: CallContext, cash: Value, days: Value) {
	if (
		!(cash instanceof Matrix || cash instanceof RefValue) ||
		!(days instanceof Matrix || days instanceof RefValue)
	) {
		if (isError(cash)) fail(cash);
		if (isError(days)) fail(days);
		fail(ERR.NUM);
	}
	// A union of areas is #VALUE!, even when the two schedules have the same size (Excel 16,
	// `__fixtures__/excel-xirr.json`).
	if (
		(cash instanceof RefValue && cash.areas.length > 1) ||
		(days instanceof RefValue && days.areas.length > 1)
	)
		fail(ERR.VALUE);
	const size = length(cash);
	if (!size || !Number.isSafeInteger(size) || size !== length(days)) fail(ERR.NUM);
	// Excel reads the dates first when both arguments are worksheet references.
	const checked =
		cash instanceof RefValue && days instanceof RefValue ? schedule(ctx, days, true) : undefined;
	const amounts = schedule(ctx, cash, false);
	const dates = checked ?? schedule(ctx, days, true);
	if (dates.invalidDate) fail(ERR.NUM);
	const first = dates.positions[0] === 0 ? dates.values[0]! : 0;
	const times: number[] = [];
	chargeArrayCells(amounts.values.length);
	let at = 0;
	for (const position of amounts.positions) {
		while (at < dates.positions.length && dates.positions[at]! < position) at++;
		const day = dates.positions[at] === position ? dates.values[at]! : 0;
		if (day < first) fail(ERR.NUM);
		times.push(day);
	}
	// A zero or blank first cash flow changes how Excel's solver ends (`leadingZeroRate`).
	return { values: amounts.values, times, origin: first, leadingZero: amounts.positions[0] !== 0 };
}

/** Below this, the halving of a leading-zero schedule's guess stops (fitted: 4.9e-9 to 5.8e-9). */
const LEADING_ZERO_END = 5e-9;

/**
 * What Excel 16 returns for a schedule whose first cash flow is zero or blank, recorded in
 * `__fixtures__/excel-xirr.json`: not the rate, but the guess (1e-5 for a zero guess) halved until
 * it is below about 5e-9; `#NUM!` for a negative guess, or when the guess discounted from the first
 * date overflows. The checks of `xirrRate` still come first.
 */
export function leadingZeroRate(times: number[], origin: number, guess: number): number {
	if (guess < 0) fail(ERR.NUM);
	for (const time of times)
		if (!Number.isFinite((1 + guess) ** ((time - origin) / 365))) fail(ERR.NUM);
	let rate = guess === 0 ? 1e-5 : guess;
	while (rate >= LEADING_ZERO_END) rate /= 2;
	return rate;
}

/** Excel gives up after 100 tries; about 28 of them halve the bracket, the rest double the guess. */
const MAX_DOUBLINGS = 71;
/** Excel finds a rate of -99.9999995% and none of -99.9999998%: nearer -100% is `#NUM!`. */
const MIN_DISCOUNT = 2.5e-9;

/**
 * XIRR the way Excel 16 searches, recovered from the low digits of the rates it returns
 * (`__fixtures__/excel-xirr.json`, `excel-xirr-search.json`): the sum of the flows picks the side of
 * zero. When it has the sign of the first flow, the rate is a loss, looked for in `[-g, 0]` and then
 * ever nearer -100%; otherwise it is a gain, looked for in `[0, g]`, `[g, 2g]`, `[2g, 4g]`..., never
 * from a negative guess. `g` is the size of the guess. The first bracket that holds a sign change is
 * halved, so a schedule with several rates ends at the one that Excel ends at.
 *
 * Trials discount to the first date (to the last one for a loss), which multiplies XNPV by a positive
 * factor and keeps it finite.
 */
export function xirrRate(
	values: number[],
	times: number[],
	guess: number,
	leading?: { origin: number },
): number {
	if (guess <= -1 || !Number.isFinite(guess)) fail(ERR.NUM);
	let first = Infinity,
		last = -Infinity,
		scale = 0;
	for (let i = 0; i < times.length; i++) {
		first = Math.min(first, times[i]!);
		last = Math.max(last, times[i]!);
		scale = Math.max(scale, Math.abs(values[i]!));
	}
	if (first === last || !scale || !values.some((v) => v < 0) || !values.some((v) => v > 0))
		fail(ERR.NUM);
	if (leading) return leadingZeroRate(times, leading.origin, guess);

	const span = (last - first) / 365;
	// Orient XNPV so that it falls through a rate: positive below it, negative above it.
	const orientation = -Math.sign(values[0]!) / scale;
	const evaluate = (rate: number) => {
		chargeWork(values.length * 3);
		const x = Math.log1p(rate);
		let y = 0,
			slope = 0;
		for (let i = 0; i < times.length; i++) {
			const years = (times[i]! - first) / 365;
			// A loss compounds without bound: scale the function and its derivative down by one factor.
			const weight = rate < 0 ? Math.exp((span - years) * x) : (1 + rate) ** -years;
			const term = values[i]! * orientation * weight;
			y += term;
			slope -= years * term;
		}
		return { y, slope };
	};

	const size = Math.abs(guess) || 1e-5;
	const total = values.reduce((sum, value) => sum + value, 0) * orientation;
	let low: number, high: number;
	if (total > 0 || (total === 0 && guess >= 0)) {
		if (guess < 0) fail(ERR.NUM);
		low = 0;
		high = size;
		for (let doubled = 0; !(evaluate(high).y <= 0); doubled++) {
			if (doubled === MAX_DOUBLINGS || !Number.isFinite(high * 2)) fail(ERR.NUM);
			low = high;
			high *= 2;
		}
	} else {
		// A guess of 100% or more starts the search for a loss at or below -100%. Excel fails there, or
		// returns a rate below -100% when every flow is whole years from the first; neither is a rate.
		if (size >= 1) fail(ERR.NUM);
		low = -size;
		high = 0;
		while (!(evaluate(low).y >= 0)) {
			high = low;
			low = (low - 1) / 2;
			if (1 + low < MIN_DISCOUNT) fail(ERR.NUM);
		}
	}

	// Halve in the rate itself, as Excel does and as far as it does; two Newton steps, kept inside
	// that last bracket, then give the remaining digits.
	for (let halved = 0; high - low > 1e-8 * (1 + low); halved++) {
		if (halved === 100) fail(ERR.NUM);
		const middle = (low + high) / 2;
		// Next to -100% the bracket ends at two neighbouring numbers before it is that narrow.
		if (middle <= low || middle >= high) break;
		if (evaluate(middle).y > 0) low = middle;
		else high = middle;
	}
	let rate = (low + high) / 2;
	for (let step = 0; step < 2; step++) {
		const { y, slope } = evaluate(rate);
		const next = Math.expm1(Math.log1p(rate) - y / slope);
		if (!Number.isNaN(next)) rate = Math.min(high, Math.max(low, next));
	}
	return rate;
}
