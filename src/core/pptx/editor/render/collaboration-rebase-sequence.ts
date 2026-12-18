/**
 * collaboration-rebase-sequence.ts: merge two versions of a list whose items have no id, such as
 * table rows and cells or chart values (see collaboration-rebase.ts).
 */
import { deepEqual } from '../../../opc/model-equality';

/** A version as its base with one run of items put in (or taken out), the others edited in place. */
interface Edit {
	/** Where the run starts in the base. */
	at: number;
	added: readonly unknown[];
	removed: number;
	/** What became of the base's item, for those that stayed. */
	itemAt: (index: number) => unknown;
}

/** Finds the place of the run that leaves the most other items unchanged; the last one if several. */
function editOf(base: readonly unknown[], next: readonly unknown[]): Edit {
	const shorter = Math.min(base.length, next.length);
	const shift = next.length - base.length;
	// How many items stay the same behind a run at `shorter`, then at each place before it.
	let same = 0;
	const behind: number[] = Array.from({ length: shorter + 1 });
	behind[shorter] = 0;
	for (let i = shorter - 1; i >= 0; i--) {
		const [old, item] = shift > 0 ? [base[i], next[i + shift]] : [base[i - shift], next[i]];
		same += deepEqual(old, item) ? 1 : 0;
		behind[i] = same;
	}
	let [at, most, before] = [0, -1, 0];
	for (let i = 0; i <= shorter; i++) {
		if (before + behind[i]! >= most) {
			[at, most] = [i, before + behind[i]!];
		}
		before += i < shorter && deepEqual(base[i], next[i]) ? 1 : 0;
	}
	return {
		at,
		added: shift > 0 ? next.slice(at, at + shift) : [],
		removed: Math.max(-shift, 0),
		itemAt: (index) => next[index < at ? index : index + shift],
	};
}

/** `room` with what `local` changed since `base`: rows put in or taken out, and items edited. */
export function rebaseSequence(
	base: readonly unknown[],
	local: readonly unknown[],
	room: readonly unknown[],
	merge: (base: unknown, local: unknown, room: unknown) => unknown,
): unknown[] {
	const [theirs, mine] = [editOf(base, room), editOf(base, local)];
	const gone = ({ at, removed }: Edit, index: number): boolean =>
		index >= at && index < at + removed;
	const result: unknown[] = [];
	for (let index = 0; index <= base.length; index++) {
		for (const { at, added } of [theirs, mine]) {
			if (at === index) {
				added.forEach((item) => result.push(item));
			}
		}
		if (index < base.length && !gone(theirs, index) && !gone(mine, index)) {
			result.push(merge(base[index], mine.itemAt(index), theirs.itemAt(index)));
		}
	}
	return result;
}

const sizeOf = (list: unknown): number => (Array.isArray(list) ? list.length : 0);

/**
 * Whether a table's rows and columns (a chart's series and categories) were changed in ways that
 * cannot be put together: every row must keep as many cells as there are columns.
 */
export function gridConflict(key: string, base: unknown, local: unknown, room: unknown): boolean {
	const [columns, rows] = key === 'tableData' ? ['columnWidths', 'rows'] : ['categories', 'series'];
	const changed = (value: unknown, field: string): boolean =>
		sizeOf((value as Record<string, unknown> | undefined)?.[field]) !==
		sizeOf((base as Record<string, unknown> | undefined)?.[field]);
	return (
		(changed(local, columns) && (changed(room, columns) || changed(room, rows))) ||
		(changed(room, columns) && changed(local, rows))
	);
}
