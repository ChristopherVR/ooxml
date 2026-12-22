/**
 * collaboration-align.ts: match the items of two versions of a list that have no id, in order, so
 * that what is alike stays together. Items may have been put in and taken out at the same time.
 */

/** What neither list has a match for between two matches. */
export interface Gap {
	base: readonly number[];
	next: readonly number[];
}

export interface Alignment {
	/** Where each base item is in the other list; undefined when it was taken out. */
	to: (number | undefined)[];
	/** What a base item could be instead when several answers are as good; undefined: taken out. */
	options: (index: number) => (number | undefined)[];
	gaps: Gap[];
	/** Too much to compare: every item is taken to be where it was. */
	guessed?: boolean;
}

/**
 * The best match. `score` is what a pair adds (below zero: rather one item gone and another new);
 * between equal answers the one with more pairs wins, then the one `prefer` gives more.
 */
export function align(
	base: number,
	next: number,
	score: (from: number, to: number) => number,
	prefer: (from: number, to: number) => number = () => 0,
): Alignment {
	const width = next + 1;
	const table = (): Float64Array => new Float64Array((base + 1) * width);
	const unit = Math.min(base, next) + 1;
	const pairs = new Float64Array(base * next);
	const run = (value: (from: number, to: number) => number): Float64Array => {
		const best = table();
		for (let from = 1; from <= base; from++) {
			for (let to = 1; to <= next; to++) {
				best[from * width + to] = Math.max(
					best[(from - 1) * width + to]!,
					best[from * width + to - 1]!,
					best[(from - 1) * width + to - 1]! + value(from - 1, to - 1),
				);
			}
		}
		return best;
	};
	for (let from = 0; from < base; from++) {
		for (let to = 0; to < next; to++) {
			pairs[from * next + to] = score(from, to) * unit + 1;
		}
	}
	const pair = (from: number, to: number): number => pairs[from * next + to]!;
	const before = run(pair);
	// `after[from][to]`: the best for the items from there on.
	const after = table();
	for (let from = base - 1; from >= 0; from--) {
		for (let to = next - 1; to >= 0; to--) {
			after[from * width + to] = Math.max(
				after[(from + 1) * width + to]!,
				after[from * width + to + 1]!,
				after[(from + 1) * width + to + 1]! + pair(from, to),
			);
		}
	}
	const most = before[base * width + next]!;
	const chosenPair = (from: number, to: number): number =>
		pair(from, to) * 4 * unit + prefer(from, to);
	const chosen = run(chosenPair);
	const to: (number | undefined)[] = Array.from({ length: base });
	for (let [from, at] = [base, next]; from > 0 && at > 0;) {
		const here = chosen[from * width + at]!;
		if (here === chosen[(from - 1) * width + at - 1]! + chosenPair(from - 1, at - 1)) {
			to[--from] = --at;
		} else if (here === chosen[from * width + at - 1]!) {
			at--;
		} else {
			from--;
		}
	}
	return {
		to,
		options(index) {
			const found: (number | undefined)[] = [];
			let canGo = false;
			for (let at = 0; at <= next; at++) {
				const start = before[index * width + at]!;
				const gone = start + after[(index + 1) * width + at]!;
				canGo ||= gone === most;
				const kept = start + (after[(index + 1) * width + at + 1] ?? 0);
				if (at < next && kept + pair(index, at) === most) {
					found.push(at);
				}
			}
			return canGo ? [...found, undefined] : found;
		},
		gaps: gapsOf(to, next),
	};
}

/** The unmatched items between two matches, where there are any. */
function gapsOf(to: readonly (number | undefined)[], next: number): Gap[] {
	const gaps: Gap[] = [];
	let base: number[] = [];
	let place = 0;
	for (let index = 0; index <= to.length; index++) {
		const end = index < to.length ? to[index] : next;
		if (end === undefined) {
			base.push(index);
			continue;
		}
		if (base.length > 0 || end > place) {
			const added = Array.from({ length: end - place }, (_, step) => place + step);
			gaps.push({ base, next: added });
		}
		base = [];
		place = end + 1;
	}
	return gaps;
}

/**
 * Pairs what is unmatched in a gap with as many items on either side: they were edited there. With
 * `uneven`, the first ones also where one side has more.
 */
export function pairGaps(found: Pick<Alignment, 'to' | 'gaps'>, uneven = false): void {
	for (const { base, next } of found.gaps) {
		if (uneven || base.length === next.length) {
			base.slice(0, next.length).forEach((from, index) => (found.to[from] = next[index]));
		}
	}
}
