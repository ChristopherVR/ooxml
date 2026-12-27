/** letter-places.ts: where in a text the letters are that a note is about. */
import type { Range, Unit } from './text-units';

/** Letters in a row with clocks in a row. */
interface Run {
	readonly clock: number;
	readonly place: number;
	length: number;
}

export class Places {
	/** The runs of each person, by clock. */
	readonly #runs = new Map<number, Run[]>();

	constructor(units: readonly Unit[]) {
		let last: Run | undefined;
		units.forEach(({ client, clock }, place) => {
			if (last && units[place - 1]!.client === client && last.clock + last.length === clock) {
				last.length++;
				return;
			}
			last = { clock, place, length: 1 };
			const runs = this.#runs.get(client);
			if (runs) {
				runs.push(last);
			} else {
				this.#runs.set(client, [last]);
			}
		});
		this.#runs.forEach((runs) => runs.sort((a, b) => a.clock - b.clock));
	}

	/** The places of the letters of `range` that are in this text. */
	of({ client, clock, length }: Range): number[] {
		const runs = this.#runs.get(client) ?? [];
		let [low, high] = [0, runs.length];
		while (low < high) {
			const middle = (low + high) >> 1;
			if (runs[middle]!.clock + runs[middle]!.length <= clock) {
				low = middle + 1;
			} else {
				high = middle;
			}
		}
		const found: number[] = [];
		for (let run = runs[low]; run && run.clock < clock + length; run = runs[++low]) {
			const end = Math.min(run.length, clock + length - run.clock);
			for (let at = Math.max(clock - run.clock, 0); at < end; at++) {
				found.push(run.place + at);
			}
		}
		return found;
	}
}
