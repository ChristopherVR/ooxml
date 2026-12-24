// Names that a merge gave because two pages, masters or styles had the same one (merge-names.ts).
// Nobody chose them, so they do not count as a change: an editor that shows a merged drawing can
// take back a page that it added, or the name that it gave one.
import { isMaster, isScope, keyOf, presenceOf } from './merge-model';
import { countedFrom } from './merge-names';
import type { Versions } from './merge-units';

type Names = [attribute: string, name: string][];
const PATH = '@Name';
const isName = (key: string): boolean => key === 'Name' || key === 'NameU';
const listOf = (node: string): string =>
	node.startsWith('style:') ? 'style' : isMaster(node) ? 'master' : 'page';

/** Whether a merge makes `after` of `before` when something else has that name. */
function isGiven(before: string, after: string): boolean {
	const { start, number } = countedFrom(before);
	const rest = after.slice(start.length);
	return after.startsWith(start) && /^\d{1,10}$/.test(rest) && Number(rest) > number;
}

/** Where one version removed or renamed something, a name that it was given in the other is none. */
export function forgetGivenNames([base, mine, theirs]: Versions): void {
	for (const [side, other] of [
		[mine, theirs],
		[theirs, mine],
	] as const) {
		let owners: Map<string, Set<string>> | undefined;
		/** What has a name in `side`. */
		const ownersOf = (list: string, name: string): ReadonlySet<string> | undefined => {
			if (!owners) {
				owners = new Map();
				for (const [key, value] of side.entries) {
					if (!key.endsWith(`|${PATH}`)) continue;
					const node = key.slice(0, -PATH.length - 1);
					for (const [attribute, own] of JSON.parse(String(value)) as Names) {
						if (!isName(attribute)) continue;
						const at = `${listOf(node)} ${own.toLowerCase()}`;
						owners.set(at, (owners.get(at) ?? new Set()).add(node));
					}
				}
			}
			return owners.get(`${list} ${name.toLowerCase()}`);
		};
		for (const [key, before] of base.entries) {
			if (!key.endsWith(`|${PATH}`)) continue;
			const node = key.slice(0, -PATH.length - 1);
			const after = side.entries.get(key);
			if (after === undefined || after === before) continue;
			if (other.entries.has(presenceOf(node)) && other.entries.get(key) === before) continue;
			if (!isScope(node) && !node.startsWith('style:')) continue;
			const [old, now] = [before, after].map((names) => JSON.parse(String(names)) as Names);
			const isOnlyGiven =
				old!.length === now!.length &&
				old!.every(([attribute, name], i) => {
					const [same, next] = now![i]!;
					if (attribute !== same) return false;
					if (name === next) return true;
					if (!isName(attribute) || !isGiven(name, next)) return false;
					const others = ownersOf(listOf(node), name);
					return !!others && [...others].some((owner) => owner !== node);
				});
			if (isOnlyGiven) side.entries.set(keyOf(node, PATH), before);
		}
	}
}
