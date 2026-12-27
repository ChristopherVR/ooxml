/** gap-ids.ts: spaces, signs and breaks that were deleted, which Yjs does not remember to have been any. */
import type { YId } from './text-units';

export interface GapIds {
	has(id: YId): boolean;
}

export class KeptGaps implements GapIds {
	readonly #most: number;
	readonly #clocks = new Map<number, Set<number>>();
	/** The same in the order they came, from `#first` on. */
	#ids: YId[] = [];
	#first = 0;

	/** Keeps the last `most`. */
	constructor(most: number) {
		this.#most = most;
	}

	has({ client, clock }: YId): boolean {
		return this.#clocks.get(client)?.has(clock) ?? false;
	}

	add({ client, clock }: YId): void {
		const clocks = this.#clocks.get(client) ?? new Set<number>();
		if (clocks.has(clock)) {
			return;
		}
		this.#clocks.set(client, clocks.add(clock));
		this.#ids.push({ client, clock });
		if (this.#ids.length - this.#first > this.#most) {
			const oldest = this.#ids[this.#first++]!;
			this.#clocks.get(oldest.client)?.delete(oldest.clock);
			if (this.#first > this.#most) {
				this.#ids = this.#ids.slice(this.#first);
				this.#first = 0;
			}
		}
	}
}
