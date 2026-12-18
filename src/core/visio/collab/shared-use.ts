// What an undo must not take away: a master or picture that shapes other people added still use.
import { masterScope } from './baseline';
import { readRenum } from './read-ids';
import { resolveMasters } from './read-parts';
import { attrOf } from './scan';
import { type SharedDrawing, mediaEntry, shapeEntry } from './schema';

/** The masters that live shapes of someone else are instances of, by key. */
function mastersInUse(shared: SharedDrawing, isOwnKey: (key: string) => boolean): Set<string> {
	const renum = readRenum(shared);
	const { masters, remap } = resolveMasters(shared, renum);
	const byId = new Map(masters.map((master) => [master.id, master.key]));
	const used = new Set<string>();
	for (const [full, value] of shared.shapes) {
		const slash = full.indexOf('/');
		if (slash < 0 || shared.dead.has(full) || shared.dead.has(full.slice(0, slash))) continue;
		if (isOwnKey(full.slice(slash + 1))) continue;
		const entry = shapeEntry(value);
		const id = entry && attrOf(entry.open, 'Master');
		if (!entry || id === undefined) continue;
		const moved = renum.get(full)?.m;
		const final = moved?.[0] === id ? moved[1] : (remap.get(entry.b ?? '')?.get(id) ?? id);
		const key = byId.get(final);
		if (key !== undefined && full.slice(0, slash) !== masterScope(key)) used.add(key);
	}
	return used;
}

/**
 * Tells which entries of the room the undo of an edit keeps. Ask while that undo runs: the values
 * it puts back are in place by then, so what still names a master or picture is what stays.
 */
export function usedByOthers(
	shared: SharedDrawing,
	isOwnKey: (key: string) => boolean,
): (map: unknown, key: string) => boolean {
	let masters: Set<string> | undefined;
	let rels: string[] | undefined;
	const masterUsed = (key: string): boolean =>
		(masters ??= mastersInUse(shared, isOwnKey)).has(key);
	const relsInUse = (): string[] => {
		const bodies = [...shared.bodies].filter(([key]) => !isOwnKey(key) && !shared.dead.has(key));
		const kept = [...shared.masters].filter(([key]) => !isOwnKey(key) || masterUsed(key));
		return [...bodies, ...kept].map(([, value]) =>
			String((value as { rels?: unknown } | null)?.rels ?? ''),
		);
	};
	return (map, key) => {
		switch (map) {
			case shared.meta:
				// The (possibly empty) list of masters: a collaborator's masters are in it too.
				return key.startsWith('masters');
			case shared.masters:
				return masterUsed(key);
			case shared.media: {
				const path = mediaEntry(shared.media.get(key))?.path;
				if (path === undefined) return false;
				const name = path.slice(path.lastIndexOf('/'));
				return (rels ??= relsInUse()).some((text) => text.includes(`${name}"`));
			}
			default:
				// The shapes, cells, connects and renumberings inside a master.
				return key.startsWith(masterScope('')) && masterUsed(key.slice(2).split('/', 1)[0]!);
		}
	};
}
