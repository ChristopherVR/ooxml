/**
 * collaboration-layouts-disputed.ts: two people who start the same room at the same moment with
 * other files, which have other layouts under the same paths.
 *
 * One of the two descriptions of a path is left in the room, and it is wrong for the slides of the
 * other person. That person's page gives these another name.
 */
import { DESCRIBED, newLayoutName } from './collaboration-layouts';
import { readEntry } from './collaboration-layouts-store';
import type { RoomParts } from './collaboration-parts';

/** Whether this page put `value`, a map of the document, there. */
function isMadeHere(value: object, ydoc: object): boolean {
	const { _item: item } = value as { _item?: { id?: { client?: unknown } } | null };
	const { clientID } = ydoc as { clientID?: unknown };
	return clientID !== undefined && item?.id?.client === clientID;
}

/** `first`: what this page said of each path, by the id of the layout. */
export function renameDisputed(
	{ ydoc, map, layouts, slideMaps }: RoomParts,
	first: Map<string, string>,
	write: (change: () => void) => void,
): void {
	const { brought, local, names, used } = layouts;
	for (const path of new Set([...brought.keys(), ...first.keys()])) {
		const text = map().get(DESCRIBED + path);
		if (text === undefined) continue;
		const mine = first.get(path);
		if (mine && readEntry(text)?.ids.some(({ layout }) => layout === mine)) continue;
		const part = local.get(path);
		first.delete(path);
		brought.delete(path);
		local.delete(path);
		if (part === undefined) continue;
		if (names.get(part) === path) names.delete(part);
		const own = slideMaps().filter(
			(slide) => slide.get('layoutPath') === path && isMadeHere(slide, ydoc),
		);
		if (own.length === 0) continue;
		const name = newLayoutName();
		local.set(name, part);
		names.set(part, name);
		brought.set(name, undefined);
		for (const slide of own) used.set(String(slide.get('id')), name);
		write(() => own.forEach((slide) => slide.set('layoutPath', name)));
	}
}
