// A page's relationships name master parts, not the master IDs used by its shapes. A joining
// peer can give the same masters different part names. Remember each target by key so that a
// collision, a gap in the names or a change of list order cannot change which master it names.
import { MASTER_TYPE, dirName, redirectTargets } from './package';
import { attrOf } from './scan';
import type { BodyEntry } from './schema';
import type { DrawingSnapshot, PageSnapshot } from './snapshot';

function redirect(
	rels: string,
	dir: string,
	find: (id: string, path: string) => string | undefined,
) {
	return redirectTargets(rels, dir, (path, tag) => {
		const id = attrOf(tag, 'Id');
		return id && attrOf(tag, 'Type') === MASTER_TYPE ? find(id, path) : undefined;
	});
}

/** Normalise the room's targets for older readers. A saved-version merge uses the original
 * relationships to find the parts in its snapshot, so leave that snapshot untouched. */
export function roomBodyFor({ masters, mastersPath }: DrawingSnapshot) {
	const dir = dirName(mastersPath ?? '');
	const byPath = new Map(
		masters.map(({ path, key }, i) => [
			path,
			{
				key,
				name: `${dir ? dir + '/' : ''}master${i + 1}.xml`,
			},
		]),
	);
	return (page: PageSnapshot): BodyEntry => {
		if (page.rels === undefined) return { shell: page.shell };
		const links: string[] = [];
		const rels = redirect(page.rels, dirName(page.path), (id, path) => {
			const master = byPath.get(path);
			if (master) links.push(id, master.key);
			return master?.name;
		});
		return { shell: page.shell, rels, ...(links.length ? { m: links } : {}) };
	};
}

/** Use only names assigned by this peer when composing the package. */
export function localMasterTargets(
	body: BodyEntry,
	path: string,
	masters: ReadonlyMap<string, string>,
): string | undefined {
	if (!body.rels || !masters.size) return body.rels;
	const keys = new Map<string, string>();
	const links = body.m ?? [];
	for (let i = 0; i < links.length; i += 2) keys.set(links[i]!, links[i + 1]!);
	// A drawing shared by an older release has no keys. With one master the target is unambiguous.
	const only = !body.m && masters.size === 1 ? masters.values().next().value : undefined;
	return redirect(body.rels, dirName(path), (id) => masters.get(keys.get(id) ?? '') ?? only);
}
