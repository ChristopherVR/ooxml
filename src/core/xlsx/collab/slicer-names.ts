// The names of the slicers of a room, which are unique in a workbook, and of their caches.
import { looksLikeReference } from '../name-text';
import type { SharedFrame } from './slicer-checks';
import type { Source } from './slicer-sources';

interface Named {
	raw: SharedFrame;
	source: Source;
	name: string;
}

/** Gives a taken name a number, going on from the last one given to the same name. */
function numbering(taken: Set<string>, join: (stem: string) => string): (base: string) => string {
	const last = new Map<string, number>();
	return (base) => {
		// Half of a surrogate pair is no text a file can hold.
		const stem = base.slice(0, 240).replace(/[\ud800-\udbff]$/, '');
		const lower = stem.toLowerCase();
		const between = join(stem);
		let n = last.get(lower) ?? 0;
		let name: string;
		do name = `${stem}${between}${++n}`;
		while (taken.has(name.toLowerCase()));
		last.set(lower, n);
		taken.add(name.toLowerCase());
		return name;
	};
}

/**
 * Two people can insert a slicer of one name at once: the later one, and its cache when that
 * filters something else, get a name of their own, the same for everyone. Sets the name of each
 * item and returns those of their caches.
 */
export function uniqueNames<T extends Named>(items: readonly T[]): Map<T, string> {
	const lower = (pick: (raw: SharedFrame) => string): Set<string> =>
		new Set(items.map(({ raw }) => pick(raw).toLowerCase()));
	const rename = numbering(
		lower((raw) => raw.name),
		() => ' ',
	);
	const renameCache = numbering(
		lower((raw) => raw.cache.name),
		(stem) => (looksLikeReference(`${stem}1`) ? '_' : ''),
	);
	const seen = new Set<string>();
	const seenCaches = new Set<string>();
	/** The caches so far by what they filter: a field of a table, or of any of some PivotTables. */
	const owners = new Map<string, Map<object, { name: string; at: number }>>();
	const out = new Map<T, string>();
	for (const [at, item] of items.entries()) {
		const { raw, source } = item;
		const name = raw.name.toLowerCase();
		if (seen.has(name)) item.name = rename(raw.name);
		seen.add(name);

		const cacheName = raw.cache.name.toLowerCase();
		const column = 'table' in source ? source.column : '';
		const by = [raw.kind, cacheName, raw.cache.field, column].join('\n');
		const known = owners.get(by) ?? new Map<object, { name: string; at: number }>();
		owners.set(by, known);
		const objects = 'table' in source ? [source.table] : source.targets.map(({ pivot }) => pivot);
		let owner: { name: string; at: number } | undefined;
		for (const object of objects) {
			const other = known.get(object);
			if (other && (!owner || other.at < owner.at)) owner = other;
		}
		if (!owner) {
			owner = {
				at,
				name: seenCaches.has(cacheName) ? renameCache(raw.cache.name) : raw.cache.name,
			};
			for (const object of objects) known.set(object, owner);
		}
		seenCaches.add(cacheName);
		out.set(item, owner.name);
	}
	return out;
}
