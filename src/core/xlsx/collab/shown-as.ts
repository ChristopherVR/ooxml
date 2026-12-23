// What this peer shows otherwise than the entry of an item says, because two people chose the same
// at one moment (see `table-ids.ts`). Showing it is no change of the item, so writing the item gives
// what the entry has, until somebody here changes it.

/** Fields that are one choice: what is shown here, and what the entry has. */
type Shown = Record<string, readonly [here: unknown, there: unknown]>;

const items = new WeakMap<object, readonly Shown[]>();

/** Notes what `item` shows; fields that are as in its entry need none. */
export function showAs(item: object, choices: readonly Shown[]): void {
	const differing = choices.filter((fields) =>
		Object.values(fields).some(([here, there]) => here !== there),
	);
	if (differing.length) items.set(item, differing);
	else items.delete(item);
}

/** `fields` of `item` as its entry has them, where they still are what was shown. */
export function asShared<T extends object>(item: object, fields: T): T {
	const out = { ...fields } as Record<string, unknown>;
	for (const shown of items.get(item) ?? []) {
		const pairs = Object.entries(shown);
		if (pairs.every(([key, [here]]) => out[key] === here))
			for (const [key, [, there]] of pairs) out[key] = there;
	}
	return out as T;
}
