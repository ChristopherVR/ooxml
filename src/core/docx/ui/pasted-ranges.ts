import type { Transaction } from 'prosemirror-state';

/** Whether a transaction is a paste, or a drop, which brings text in the same way. */
export const isPasteOrDrop = (tr: Transaction): boolean =>
	/^(?:paste|drop)$/.test(String(tr.getMeta('uiEvent')));

/** Where a paste among `transactions` put its content, in the document after all of them. */
export function pastedRanges(
	transactions: readonly Transaction[],
	pasted: (tr: Transaction) => boolean = (tr) => tr.getMeta('uiEvent') === 'paste',
): { from: number; to: number }[] {
	const ranges: { from: number; to: number }[] = [];
	transactions.forEach((tr, at) => {
		if (!pasted(tr)) return;
		tr.steps.forEach((step, index) =>
			step.getMap().forEach((_from, _to, start, end) => {
				if (end <= start) return;
				let from = tr.mapping.slice(index + 1).map(start, 1);
				let to = tr.mapping.slice(index + 1).map(end, -1);
				for (const later of transactions.slice(at + 1)) {
					from = later.mapping.map(from, 1);
					to = later.mapping.map(to, -1);
				}
				if (to > from) ranges.push({ from, to });
			}),
		);
	});
	return ranges;
}

/** Whether a transaction came from the collaboration room (a coauthor's change, or its undo). */
export const fromRoom = (tr: Transaction): boolean =>
	Boolean((tr.getMeta('y-sync$') as { isChangeOrigin?: boolean } | undefined)?.isChangeOrigin);
