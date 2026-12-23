// Numbers for names that two people gave at the same moment.
import { looksLikeReference } from '../name-text';

/** What stands between a name and its number, so that the two do not read as a cell. */
export const numberName = (stem: string): string => (looksLikeReference(`${stem}1`) ? '_' : '');

/**
 * Gives a name the first free number, going on from the last one given to the same name. The names
 * it gives are taken from then on; `join` is what stands before the number.
 */
export function numbering(
	taken: Set<string>,
	join: (stem: string) => string,
): (base: string) => string {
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
