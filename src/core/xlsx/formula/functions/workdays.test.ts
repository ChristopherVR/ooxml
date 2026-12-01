// WORKDAY / NETWORKDAYS(.INTL) are computed in closed form; they must equal the day-by-day
// definition for every input, and answer huge spans and day counts without stepping through them.
import { describe, expect, it } from 'vitest';
import { weekdayOf } from '../date-serial';
import { calc, E } from '../test-helpers';

/** The old day-by-day definition, kept here as the reference. */
function refNetwork(start: number, end: number, weekend: Set<number>, hol: Set<number>): number {
	const a = Math.floor(start);
	const b = Math.floor(end);
	const step = a <= b ? 1 : -1;
	let count = 0;
	for (let d = a; step > 0 ? d <= b : d >= b; d += step)
		if (!weekend.has(weekdayOf(d, false)) && !hol.has(d)) count++;
	return count * step;
}
function refWorkday(start: number, days: number, weekend: Set<number>, hol: Set<number>): number {
	let d = Math.floor(start);
	let remaining = Math.trunc(days);
	const step = remaining >= 0 ? 1 : -1;
	while (remaining !== 0) {
		d += step;
		if (d < 0) return -1;
		if (!weekend.has(weekdayOf(d, false)) && !hol.has(d)) remaining -= step;
	}
	return d;
}

// Small seeded generator (mulberry32) so a failure reproduces.
function rng(seed: number): () => number {
	let a = seed;
	return () => {
		a = (a + 0x6d2b79f5) | 0;
		let t = Math.imul(a ^ (a >>> 15), 1 | a);
		t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
		return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
	};
}

const WEEKENDS: [string, Set<number>][] = [
	['"0000011"', new Set([6, 0])],
	['"1000001"', new Set([1, 0])],
	['"0111110"', new Set([2, 3, 4, 5, 6])],
	['"0000000"', new Set()],
	['"1111110"', new Set([1, 2, 3, 4, 5, 6])],
];

describe('WORKDAY / NETWORKDAYS closed form', () => {
	it('matches the day-by-day definition on random spans, weekends and holidays', () => {
		const rand = rng(20251201);
		for (let i = 0; i < 400; i++) {
			const start = 1 + Math.floor(rand() * 60000) + (rand() < 0.3 ? 0.7 : 0);
			const span = Math.floor(rand() * 900) * (rand() < 0.4 ? -1 : 1);
			const [wf, wk] = WEEKENDS[Math.floor(rand() * WEEKENDS.length)] as [string, Set<number>];
			const hols = new Set<number>();
			const cells: Record<string, number> = {};
			const count = Math.floor(rand() * 5);
			for (let h = 0; h < count; h++) {
				const v = Math.floor(start) + Math.floor((rand() - 0.5) * 1200);
				if (v < 0) continue;
				hols.add(v);
				cells[`A${h + 1}`] = v;
			}
			const hr = hols.size ? `,A1:A${count}` : '';
			if (hols.size === count && count > 0) {
				const net = calc(`NETWORKDAYS.INTL(${start},${start + span},${wf}${hr})`, cells);
				expect(net, `net ${start} ${span} ${wf} ${[...hols]}`).toBe(
					refNetwork(start, start + span, wk, hols),
				);
				if (wk.size < 7 && start + span >= 0) {
					const w = calc(`WORKDAY.INTL(${start},${span},${wf}${hr})`, cells);
					const expected = refWorkday(start, span, wk, hols);
					if (expected >= 0) expect(w, `wd ${start} ${span} ${wf} ${[...hols]}`).toBe(expected);
				}
			} else if (count === 0) {
				expect(calc(`NETWORKDAYS.INTL(${start},${start + span},${wf})`)).toBe(
					refNetwork(start, start + span, wk, hols),
				);
			}
		}
	});

	it('keeps the documented behaviour: zero days, all-weekend, sign and weekday weekends', () => {
		expect(calc('WORKDAY(45000,0)')).toBe(45000);
		expect(calc('WORKDAY.INTL(45000,5,"1111111")')).toEqual(E.VALUE);
		expect(calc('NETWORKDAYS.INTL(45000,45010,"1111111")')).toBe(0);
		expect(calc('NETWORKDAYS(45010,45000)')).toBe(
			-refNetwork(45000, 45010, new Set([0, 6]), new Set()),
		);
		expect(calc('WORKDAY(45000,10)')).toBe(refWorkday(45000, 10, new Set([0, 6]), new Set()));
	});

	it('steps back past serial 0 as an error, as day by day', () => {
		expect(calc('WORKDAY(1,-5)')).toEqual(E.NUM);
		expect(calc('WORKDAY(10,-5)')).toBe(refWorkday(10, -5, new Set([0, 6]), new Set()));
	});

	it('is an error from a start below -1 going forward, as day by day (its first step is below 0)', () => {
		expect(calc('WORKDAY(-5,10)')).toEqual(E.NUM);
		expect(calc('WORKDAY(-2,1)')).toEqual(E.NUM);
		expect(calc('WORKDAY(-1,5)')).toBe(refWorkday(-1, 5, new Set([0, 6]), new Set()));
		expect(calc('WORKDAY(-5,0)')).toBe(-5);
	});

	it('is an error where a day past 2^53 has no next day, instead of looping', () => {
		// Past Number.MAX_SAFE_INTEGER, d + 1 === d: a step loop there never ends.
		expect(calc('NETWORKDAYS(1,1E16)')).toEqual(E.NUM);
		expect(calc('NETWORKDAYS(1E16,1)')).toEqual(E.NUM);
		expect(calc('NETWORKDAYS.INTL(1,1E16,"0000011")')).toEqual(E.NUM);
		expect(calc('WORKDAY(1E16,1)')).toEqual(E.NUM);
		expect(calc('WORKDAY(1,1E17)')).toEqual(E.NUM);
		expect(calc('WORKDAY(1,-1E17)')).toEqual(E.NUM);
		expect(calc('WORKDAY.INTL(1,1E16,"0000011")')).toEqual(E.NUM);
		// Just inside the safe range still answers.
		expect(calc('NETWORKDAYS(1,1E15)')).toBeGreaterThan(0);
		expect(calc('WORKDAY(1,1E14)')).toBeGreaterThan(1e14);
	});

	it('answers huge day counts and spans without stepping through them', () => {
		const started = performance.now();
		const far = calc('WORKDAY(1,2E8)') as number;
		expect(performance.now() - started).toBeLessThan(500);
		// 2E8 working days is 4E7 weeks of five, less one day to step: 2.8E8 days on.
		expect(far).toBe(1 + 7 * 39_999_999 + (refWorkday(1, 5, new Set([0, 6]), new Set()) - 1));
		expect(calc(`NETWORKDAYS(2,${far})`)).toBe(2e8);
		expect(calc('NETWORKDAYS.INTL(1,1E12,"0000011")')).toBe(
			calc('NETWORKDAYS.INTL(1,1E12,1)') as number,
		);
		expect(calc('WORKDAY(1,1E12)')).toBeGreaterThan(1e12);
		expect(performance.now() - started).toBeLessThan(500);
	});
});
