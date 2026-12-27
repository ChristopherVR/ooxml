// The named cell styles of a shared workbook. They stand beside the cell formats (`xlsx:styles`),
// under `n:` and the name in lower case, and follow the same rules: the first to use one writes it,
// nobody removes it, and undoing leaves it, since others may have used it by then. A build that does
// not know them reads that map by the keys its cells name, and so passes over them.
import type { CellStyle, Workbook } from '../model';
import { isRecord, isWhole, sameJson } from './checks';
import type { SharedEntries } from './look';
import { isXmlText } from './shape-grammar';

type NamedStyle = Workbook['namedStyles'][number];
export const NAMED = 'n:';
/** More than any workbook can hold; the rest of a room's stay out. */
const MAX_NAMED = 4096;

const keyOf = (name: string): string => `${NAMED}${name.toLowerCase()}`;

export function writeNamedStyles(workbook: Workbook, styles: SharedEntries): void {
	for (const { name, style, builtinId } of workbook.namedStyles) {
		const key = keyOf(name);
		if (!styles.has(key))
			styles.set(key, {
				n: name,
				s: structuredClone(style),
				...(builtinId !== undefined && { b: builtinId }),
			});
	}
}

/** Reads the named styles of the room; `adopt` leaves only those, when it has any. */
export function applyNamedStyles(
	workbook: Workbook,
	styles: SharedEntries,
	isStyle: (raw: unknown) => raw is CellStyle,
	adopt: boolean,
	refuse?: (field: string) => void,
): boolean {
	const own = new Map(workbook.namedStyles.map((entry) => [keyOf(entry.name), entry]));
	const next = new Map<string, NamedStyle>();
	let changed = false;
	for (const key of styles.keys()) {
		if (!key.startsWith(NAMED)) continue;
		const raw = styles.get(key);
		if (
			next.size >= MAX_NAMED ||
			!isRecord(raw) ||
			!isXmlText(raw.n, 255) ||
			keyOf(raw.n) !== key ||
			!isStyle(raw.s) ||
			!(raw.b === undefined || isWhole(raw.b, 0, 65_535))
		) {
			refuse?.('named');
			continue;
		}
		const entry: NamedStyle = { name: raw.n, style: structuredClone(raw.s) };
		if (raw.b !== undefined) entry.builtinId = raw.b as number;
		const known = own.get(key);
		const same = known && sameJson(known, entry);
		changed ||= !same;
		next.set(key, same ? known : entry);
	}
	if (!next.size) return false;
	const normal = keyOf('Normal');
	for (const [key, entry] of own)
		if (!next.has(key) && (!adopt || key === normal)) next.set(key, entry);
	if (!changed && next.size === own.size) return false;
	const first = next.get(normal);
	workbook.namedStyles = [
		...(first ? [first] : []),
		...[...next].flatMap(([key, entry]) => (key === normal ? [] : [entry])),
	];
	return true;
}
