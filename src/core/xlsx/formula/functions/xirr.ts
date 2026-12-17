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

/** Solve in log(1 + rate), keeping every trial in the discount function's domain.
 * Changing the origin to the first nonzero flow multiplies XNPV by a positive
 * factor. It avoids underflow when a leading blank put the start date years away. */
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
	// Accelerate convergence for a unique positive root and a non-negative guess.
	// If the first cash flow is opposite to all later flows and dominates at high rates,
	// then the sign at zero tells us which side the root is on.
	const initialSign = Math.sign(values[0]!);
	const bisectRegularly =
		guess >= 0 &&
		times[0] === first &&
		values.every(
			(value, index) => index === 0 || (times[index]! > first && Math.sign(value) !== initialSign),
		) &&
		Math.sign(values.reduce((total, value) => total + value / scale, 0)) === -initialSign;
	const span = (last - first) / 365;
	const minimum = Math.log(Number.EPSILON / 2);
	const maximum = Math.log(Number.MAX_VALUE);
	const start = Math.log1p(guess);
	let x = start;
	let previous: { x: number; y: number } | undefined;
	let low: { x: number; y: number } | undefined;
	let high: { x: number; y: number } | undefined;
	let search = 0;
	for (let attempt = 0; attempt < 100; attempt++) {
		chargeWork(values.length * 3);
		let y = 0,
			slope = 0,
			magnitude = 0;
		for (let i = 0; i < times.length; i++) {
			const years = (times[i]! - first) / 365;
			// Scale the function and its analytic derivative by the same factor.
			const weight = Math.exp((x < 0 ? span - years : -years) * x);
			const term = (values[i]! / scale) * weight;
			y += term;
			slope -= years * term;
			magnitude += Math.abs(term);
		}
		const delta = y / slope;
		if (magnitude && (y === 0 || (Math.abs(delta) < 1e-12 && Math.abs(y) < magnitude * 1e-10))) {
			const rate = Math.expm1(x);
			if (Number.isFinite(rate) && rate > -1) return rate;
			fail(ERR.NUM);
		}
		if (low && high) {
			if (Math.sign(y) === Math.sign(low.y)) low = { x, y };
			else high = { x, y };
		} else if (previous && Math.sign(y) !== Math.sign(previous.y)) {
			[low, high] = previous.x < x ? [previous, { x, y }] : [{ x, y }, previous];
		}
		let next = x - delta;
		if (low && high) {
			// Newton can stay near a bracket edge for many steps on long schedules.
			// Alternating with bisection guarantees the bracket keeps shrinking.
			if ((bisectRegularly && attempt % 2 === 0) || !(next > low.x && next < high.x))
				next = (low.x + high.x) / 2;
		} else if (
			!(next >= minimum && next <= maximum) ||
			next === x ||
			next === previous?.x ||
			attempt >= 24
		) {
			// Search on both sides of the supplied guess when Newton stalls.
			const step = 0.125 * 2 ** Math.floor(search / 2);
			next = Math.max(minimum, Math.min(maximum, start + (search++ % 2 ? step : -step)));
			if (step > 2 * (maximum - minimum)) break;
		}
		previous = { x, y };
		x = next;
	}
	fail(ERR.NUM);
}
