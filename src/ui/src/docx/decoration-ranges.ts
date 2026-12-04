import type { Decoration, DecorationSet } from 'prosemirror-view';

/** The decorations of `set` lying wholly inside `from`..`to` (`find` also returns those touching it). */
export function decorationsWithin(set: DecorationSet, from: number, to: number): Decoration[] {
	return set.find(from, to).filter((decoration) => decoration.from >= from && decoration.to <= to);
}
