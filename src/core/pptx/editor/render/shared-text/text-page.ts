/** text-page.ts: what the parts that set a shared text right know of the page they run in. */
import type { DeltaOp } from '../collaboration-text-codec';
import type { Unit, YId, YText, YTransaction } from './text-units';
import type { WordNotes } from './word-notes';

export interface TextPage {
	readonly clientID: number;
	/** The page's ids in this room: Yjs may give it another one. */
	readonly ids: ReadonlySet<number>;
	readonly notes: WordNotes;
	/** The clock of what the page writes next. */
	clock(): number;
	/** The letters of `text` after `transaction`, which is over. */
	units(text: YText, transaction?: YTransaction): readonly Unit[] | undefined;
	/** Change a text without that being anybody's edit. */
	repair(run: (transaction: YTransaction) => void): void;
}

export const keyOf = ({ client, clock }: YId): string => `${client}.${clock}`;

/** How many letters live before `place` in the list of units: where that is in the text. */
export function indexAt(units: readonly Unit[], place: number): number {
	let index = 0;
	for (let at = 0; at < place; at++) {
		index += Number(units[at]!.alive);
	}
	return index;
}

/** The letters of `text` from `from` up to `to`. */
export function sliceOf(text: YText, from: number, to: number): DeltaOp[] {
	let start = 0;
	return text.toDelta().flatMap(({ insert, attributes }) => {
		const letters = insert as string;
		const part = letters.slice(Math.max(from - start, 0), Math.max(to - start, 0));
		start += letters.length;
		return part ? [{ insert: part, attributes: attributes ?? {} }] : [];
	});
}

/** Write `parts` at `index`; returns where they end. */
export function insertParts(text: YText, index: number, parts: readonly DeltaOp[]): number {
	let to = index;
	for (const { insert, attributes } of parts) {
		text.insert(to, insert as string, { ...attributes });
		to += (insert as string).length;
	}
	return to;
}

/** Keep the last `most` keys. */
export function forget(list: Pick<Set<string>, 'size' | 'keys' | 'delete'>, most: number): void {
	for (const key of list.keys()) {
		if (list.size <= most) {
			return;
		}
		list.delete(key);
	}
}
