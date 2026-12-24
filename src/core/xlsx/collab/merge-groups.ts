// Collects the entries that a choice has to settle together. Two claims that share an entry become
// one overlap, named after the larger of them.
import type { MergeOverlapStep } from '../../text/merge-overlap';

/** How much a claim covers; the largest one names the overlap. */
export const RANK = { entry: 1, group: 2, range: 3, lines: 4, settings: 5, sheet: 6 } as const;
export type Rank = (typeof RANK)[keyof typeof RANK];

export interface Claim {
	rank: Rank;
	place: readonly MergeOverlapStep[];
	issue: string;
}
export interface Group {
	keys: string[];
	claims: Claim[];
}

export class Groups {
	private readonly parents = new Map<string, string>();
	private readonly claims = new Map<string, Claim[]>();

	has(key: string): boolean {
		return this.parents.has(key);
	}

	private root(key: string): string {
		let root = key;
		for (let next = this.parents.get(root); next !== undefined && next !== root;) {
			root = next;
			next = this.parents.get(root);
		}
		for (let at = key; at !== root;) {
			const next = this.parents.get(at)!;
			this.parents.set(at, root);
			at = next;
		}
		return root;
	}

	/** Settles `keys` with one choice. Returns whether that is news. */
	claim(keys: readonly string[], claim?: Claim): boolean {
		const [first] = keys;
		if (first === undefined) return false;
		let isNew = false;
		for (const key of keys)
			if (!this.parents.has(key)) {
				this.parents.set(key, key);
				isNew = true;
			}
		const root = this.root(first);
		for (const key of keys) {
			const other = this.root(key);
			if (other === root) continue;
			this.parents.set(other, root);
			isNew = true;
			const moved = this.claims.get(other);
			if (moved) this.claims.set(root, [...(this.claims.get(root) ?? []), ...moved]);
			this.claims.delete(other);
		}
		if (claim) this.claims.set(root, [...(this.claims.get(root) ?? []), claim]);
		return isNew;
	}

	all(): Group[] {
		const groups = new Map<string, Group>();
		for (const key of this.parents.keys()) {
			const root = this.root(key);
			const group = groups.get(root) ?? { keys: [], claims: this.claims.get(root) ?? [] };
			group.keys.push(key);
			groups.set(root, group);
		}
		return [...groups.values()];
	}
}
