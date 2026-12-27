/**
 * known-words.ts: from when on each person of a text is sure to have known what another one wrote.
 *
 * Whoever writes next to a letter has seen it, with all that its author wrote before it, and knows
 * that from then on.
 */
import type { Unit, YId } from './text-units';

/** From `at` on, somebody knew what the other had written up to `seen`. */
interface Seen {
	readonly at: number;
	readonly seen: number;
}

export class KnownWords {
	readonly #seen = new Map<string, Seen[]>();

	constructor(units: readonly Unit[]) {
		const all = new Map<string, Seen[]>();
		for (const { client, clock, origin, rightOrigin } of units) {
			for (const id of [origin, rightOrigin]) {
				if (id && id.client !== client) {
					const key = `${client}/${id.client}`;
					const found = all.get(key);
					// The letters of one piece all have the neighbours it was put between.
					if (found?.at(-1)?.seen === id.clock && found.at(-1)!.at <= clock) {
						continue;
					}
					if (found) {
						found.push({ at: clock, seen: id.clock });
					} else {
						all.set(key, [{ at: clock, seen: id.clock }]);
					}
				}
			}
		}
		for (const [key, found] of all) {
			let most = -1;
			this.#seen.set(
				key,
				found
					.sort((a, b) => a.at - b.at)
					.filter(({ seen }) => {
						const isMore = seen > most;
						most = Math.max(most, seen);
						return isMore;
					}),
			);
		}
	}

	/** Whether who wrote `letter` knew what `other` stands for when they did. */
	has({ client, clock }: YId, other: YId): boolean {
		const found = this.#seen.get(`${client}/${other.client}`) ?? [];
		let [low, high] = [0, found.length];
		while (low < high) {
			const middle = (low + high) >> 1;
			if (found[middle]!.seen < other.clock) {
				low = middle + 1;
			} else {
				high = middle;
			}
		}
		return found[low] !== undefined && found[low]!.at <= clock;
	}
}
