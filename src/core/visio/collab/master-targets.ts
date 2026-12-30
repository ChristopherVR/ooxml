// A page's relationships name master parts, not the master IDs used by its shapes. A joining
// peer can give the same masters different part names. Remember each target by key so that a
// collision, a gap in the names or a change of list order cannot change which master it names.
import { MASTER_TYPE, dirName, redirectTargets } from './package';
import { attrOf } from './scan';
import type { BodyEntry } from './schema';
import type { MasterSnapshot, PageSnapshot } from './snapshot';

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

/** The literal targets also work for a fresh join on releases that only know the XML. */
export function nameMasterTargets(pages: PageSnapshot[], masters: MasterSnapshot[], list: string) {
	const dir = dirName(list);
	const byPath = new Map(
		masters.map(({ path, key }, i) => [
			path,
			{
				key,
				name: `${dir ? dir + '/' : ''}master${i + 1}.xml`,
			},
		]),
	);
	for (const page of pages) {
		if (!page.rels) continue;
		const links: string[] = [];
		page.rels = redirect(page.rels, dirName(page.path), (id, path) => {
			const master = byPath.get(path);
			if (master) links.push(id, master.key);
			return master?.name;
		});
		if (links.length) page.m = links;
	}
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
