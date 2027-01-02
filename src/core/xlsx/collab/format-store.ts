// The conditional formats of a sheet lie in two maps and are one list: `xlsx:cf`, which every release
// reads, and `xlsx:rules` for those an earlier release must not be given (`isLateFormat`). A format
// has one key in both, so an edit that makes it the one or the other is a change of one entry, and
// what others did to it at the same time meets that change instead of standing beside it.
import { isLateFormat } from './part-specs';
import type { KeyedStore, PrefixStore } from './keyed';
import { isRecord } from './schema';

export class FormatStore implements KeyedStore {
	constructor(
		private readonly cf: PrefixStore,
		private readonly rules: PrefixStore,
		private readonly sheetName: string,
	) {}

	/** With an entry in both maps, which two edits at once can leave, the one in `rules` counts. */
	*entries(): IterableIterator<[string, unknown]> {
		for (const entry of this.cf.entries()) if (!this.rules.has(entry[0])) yield entry;
		yield* this.rules.entries();
	}

	has(key: string): boolean {
		return this.rules.has(key) || this.cf.has(key);
	}

	keys(): string[] {
		return [...this.entries()].map(([key]) => key);
	}

	clocks(): ReturnType<KeyedStore['clocks']> {
		return this.cf.clocks();
	}

	delete(key: string): void {
		this.rules.delete(key);
		this.cf.delete(key);
	}

	/**
	 * An entry stays in the map it is in, so an earlier release keeps what it has on screen, also a
	 * rule of this kind that it made itself. Only an edit that makes a plain rule one of them moves it.
	 */
	setIfChanged(key: string, value: unknown): void {
		const moved = this.rules.has(key) || (this.isLate(value) && !this.isLate(this.cf.get(key)));
		(moved ? this.rules : this.cf).setIfChanged(key, value);
		if (moved) this.cf.delete(key);
	}

	private isLate(entry: unknown): boolean {
		return isRecord(entry) && isLateFormat(entry.d, this.sheetName);
	}
}
