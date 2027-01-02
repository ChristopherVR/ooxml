// The entries of a list of drawings. Part of the kit, not of the collaboration
// binding, which is near its size limit.
import type { KeyedStore, PartIds, PrefixStore } from '../collab/keyed';
import type { DrawingObject, Worksheet } from '../model';
import { isGroup, isMovedLinks, splitLinks, withMovedLinks } from './group-links';
import { isFit, isRecord } from './checks';

const PLACE = '@';
const MEMBER = '+';
const BESIDE = '~';

/** The entries of a list of drawings on one sheet, each with what it is and its place as one. */
export interface PlacedStore extends KeyedStore {
	/** Moving an item whose new bytes are missing must leave its content reference intact. */
	move: (key: string, anchor: unknown) => void;
	/** Whether the room has the drawing of this key, and nothing on how it goes with the cells. */
	lacksFit: (key: string) => boolean;
	/** Notes how the control of an entry goes with the cells, unless a later release has. */
	noteFit: (key: string, editAs: unknown) => void;
}

/**
 * A list of drawings with two values per item: `key` what it is, `key@` its place `{ i, a }` (the
 * order and the anchor). Someone moves a drawing, or inserts rows above it, while another person
 * changes its text: both stay. An embedded document can replace both values in one edit (new
 * contents with a new size), so its separate membership key lets a simultaneous delete still win.
 * `key~` is what earlier releases cannot take in either of them: how a control goes with the cells
 * (`editAs`) and where the links of the shapes in a group went (`group-links.ts`). They skip that
 * key, where they would refuse the item for one more field, and do not lose it when they move the
 * drawing, as they would in the place. What a later release wrote there is ignored and left.
 */
export function placedStore(all: PrefixStore, membership: boolean): PlacedStore {
	const noteFit = (key: string, editAs: unknown): void => {
		const beside = all.get(key + BESIDE);
		if (beside === undefined || isFit(beside)) all.setIfChanged(key + BESIDE, editAs);
	};
	return {
		*entries() {
			for (const [key, content] of all.entries()) {
				if (membership && all.get(key + MEMBER) !== true) continue;
				const place = key.endsWith(PLACE) ? undefined : all.get(key + PLACE);
				if (!isRecord(place) || !isRecord(content)) continue;
				const beside = all.get(key + BESIDE);
				const fit = isFit(beside) ? { editAs: beside } : {};
				const now = withMovedLinks(content, beside);
				yield [key, { i: place.i, d: { ...now, anchor: place.a, ...fit } }];
			}
		},
		has: (key) => all.has(key) || all.has(key + PLACE) || (membership && all.has(key + MEMBER)),
		keys() {
			return [...this.entries()].map(([key]) => key);
		},
		clocks: () => all.clocks(),
		delete(key) {
			all.delete(key);
			all.delete(key + PLACE);
			all.delete(key + BESIDE);
			if (membership) all.delete(key + MEMBER);
		},
		move(key, anchor) {
			const place = all.get(key + PLACE);
			if (isRecord(place))
				all.setIfChanged(key + PLACE, { i: place.i, a: structuredClone(anchor) });
		},
		lacksFit: (key) => all.has(key) && !all.has(key + BESIDE),
		noteFit,
		setIfChanged(key, value) {
			const { i, d } = value as { i: number; d: Record<string, unknown> };
			const { anchor, editAs, ...content } = d;
			const beside = all.get(key + BESIDE);
			if (isGroup(content)) {
				const isKnown = beside === undefined || isMovedLinks(beside);
				const split = isKnown ? splitLinks(content, all.get(key), beside) : { content };
				all.setIfChanged(key, split.content);
				if (split.moved) all.setIfChanged(key + BESIDE, split.moved);
				else if (isKnown) all.delete(key + BESIDE);
			} else all.setIfChanged(key, content);
			all.setIfChanged(key + PLACE, { i, a: anchor });
			if (editAs !== undefined) noteFit(key, editAs);
			if (membership) all.setIfChanged(key + MEMBER, true);
		},
	};
}

/**
 * What this peer knows of how the controls of a sheet go with the cells and a room of an earlier
 * release does not say, as what writes it.
 */
export const missingFits = (
	sheet: Worksheet,
	{ byItem }: PartIds,
	all: PrefixStore,
): (() => void)[] => {
	const store = placedStore(all, false);
	return sheet.drawings.flatMap((drawing: DrawingObject) => {
		const key = byItem.get(drawing);
		if (drawing.kind !== 'formControl' || !drawing.editAs || !key || !store.lacksFit(key))
			return [];
		return [() => store.noteFit(key, drawing.editAs)];
	});
};
