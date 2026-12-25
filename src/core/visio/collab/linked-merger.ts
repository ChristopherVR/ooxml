// The merger of an editor that shows what others store while a drawing is open. A saved file holds
// numbers only, and a merge gives some of them again: this one remembers where the pages and shapes
// of the drawings it combined are in the results, so that a selection, an undo step and the next
// merge mean the same shape.
import type { SnapshotMergeOptions, SnapshotMergeResult } from '../../opc/merge-snapshots';
import { type DrawingChanges, compareDrawings } from './compare-drawings';
import { type DrawingLink, joinLinks } from './drawing-link';
import { combineDrawings } from './merge-snapshots';

interface Combined {
	local: Uint8Array;
	result: Uint8Array;
	link: DrawingLink | undefined;
}
/** Merges whose result is not shown yet: a save that met several newer versions makes a few. */
const MAX_REMEMBERED = 4;

const isSame = (a: Uint8Array, b: Uint8Array): boolean =>
	a === b || (a.length === b.length && a.every((value, i) => value === b[i]));

export interface LinkedMerger {
	merge(
		base: Uint8Array,
		local: Uint8Array,
		remote: Uint8Array,
		options?: SnapshotMergeOptions,
	): Promise<SnapshotMergeResult>;
	/** What an editor that shows `open` needs to show `newer`, a version that came from it. */
	compare(open: Uint8Array, newer: Uint8Array): Promise<DrawingChanges>;
	/** For the editor's history (`DocumentHistory.receive`). */
	readonly join: typeof joinLinks;
}

export function createLinkedMerger(): LinkedMerger {
	let remembered: Combined[] = [];

	/** The link from `from` to `to`, if `from` was combined with others on the way there. */
	async function known(
		from: Uint8Array,
		to: Uint8Array,
	): Promise<DrawingLink | 'same' | undefined> {
		const steps = remembered.filter(({ local }) => isSame(local, from));
		const exact = steps.find(({ result }) => isSame(result, to));
		if (exact) return exact.link ?? 'same';
		const last = steps.at(-1);
		if (!last) return undefined;
		// Somebody changed the combined drawing once more.
		return joinLinks(last.link, (await compareDrawings(last.result, to)).link) ?? 'same';
	}

	return {
		join: joinLinks,
		async merge(base, local, remote, options) {
			const theirs = await known(base, remote).catch(() => undefined);
			const result = await combineDrawings(base, local, remote, {
				...options,
				...(theirs ? { links: { theirs } } : {}),
			});
			if (result.status !== 'merged') return result;
			if (result.carried) {
				const combined = { local, result: result.bytes, link: result.carried.mine };
				remembered = [...remembered, combined].slice(-MAX_REMEMBERED);
			}
			return { status: 'merged', bytes: result.bytes };
		},
		compare: async (open, newer) => compareDrawings(open, newer, await known(open, newer)),
	};
}
