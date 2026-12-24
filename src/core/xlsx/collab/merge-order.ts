// The order of the sheets. Sheets that a version added keep their place after the one before them.
import type { MergeSide } from '../../text/merge-overlap';
import { snapshotEqual } from '../../collab/merge-values';

/** The key that a choice of the order goes by; the order is no entry. */
export const ORDER = 'book/order';

type Orders = readonly [readonly string[], readonly string[], readonly string[]];

/** The sheets that all versions have, in the order of each. */
const common = (orders: Orders) =>
	orders.map((own) => own.filter((id) => orders.every((other) => other.includes(id))));

export function isOrderOpen(orders: Orders): boolean {
	const [base, mine, theirs] = common(orders);
	return !snapshotEqual(base, mine) && !snapshotEqual(base, theirs) && !snapshotEqual(mine, theirs);
}

export function mergeOrder(
	orders: Orders,
	side: MergeSide | undefined,
	kept: ReadonlySet<string>,
): string[] {
	const [base, mine] = common(orders);
	const isMine = side ? side === 'mine' : !snapshotEqual(base, mine);
	const first = isMine ? orders[1] : orders[2];
	const out = [...first];
	for (const own of [isMine ? orders[2] : orders[1], orders[0]])
		own.forEach((id, at) => {
			if (out.includes(id)) return;
			const before = own
				.slice(0, at)
				.reverse()
				.find((other) => out.includes(other));
			out.splice(before === undefined ? 0 : out.indexOf(before) + 1, 0, id);
		});
	return out.filter((id) => kept.has(id));
}
