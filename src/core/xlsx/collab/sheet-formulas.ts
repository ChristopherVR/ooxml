import { deleteSheetInFormula, renameSheetInFormula } from '../edit/deps';
import { sheetNameProblem } from '../workbook';
import { isRecord } from './schema';
import type { SheetEntry } from './sheets';

type Rename = { key: string; from: string; to: string };

export function isSheetReference(tab: unknown): tab is [string, string] {
	return (
		Array.isArray(tab) &&
		tab.length === 2 &&
		typeof tab[0] === 'string' &&
		tab[0].length > 0 &&
		tab[0].length <= 128 &&
		typeof tab[1] === 'string' &&
		!sheetNameProblem(tab[1])
	);
}

/** The tab and a formula can have different winners in Yjs. Only an automatic
 * rewrite carries a sheet key. A later edit using the same name is independent. */
export class SheetFormulas {
	private readonly names: Map<string, string>;
	private readonly renames: Rename[] = [];

	constructor(entries: readonly SheetEntry[]) {
		this.names = new Map(entries.map(({ key, name }) => [key, name]));
	}

	note(key: string, to: string) {
		const from = this.names.get(key);
		if (from && from !== to) this.renames.push({ key, from, to });
	}

	/** Keep the formula readable by older editors. Preserve its reference through
	 * unrelated changes to a cell's format or result or a name's comment. */
	write<T extends { f?: string }>(entry: T, raw: unknown) {
		if (!entry.f || !isRecord(raw) || typeof raw.f !== 'string') return entry;
		const before = this.read(raw);
		if (!isRecord(before) || typeof before.f !== 'string' || before.f.length > 8192) return entry;
		if (entry.f === before.f)
			return isSheetReference(raw.tab) ? { ...entry, f: raw.f, tab: raw.tab } : entry;
		for (const { key, from, to } of this.renames)
			if (renameSheetInFormula(before.f, from, to) === entry.f) return { ...entry, tab: [key, to] };
		return entry;
	}

	read(raw: unknown): unknown {
		if (
			!isRecord(raw) ||
			!isSheetReference(raw.tab) ||
			typeof raw.f !== 'string' ||
			raw.f.length > 8192
		)
			return raw;
		const { tab, ...entry } = raw;
		const [key, to] = tab;
		const name = this.names.get(key);
		if (name === to) return entry;
		const f = !name ? deleteSheetInFormula(raw.f, to) : renameSheetInFormula(raw.f, to, name);
		if (f === raw.f) return entry;
		if ('n' in entry) return { ...entry, f };
		// A cached result for a different tab must never become the value saved here.
		const { v: _value, t: _type, ...rest } = entry;
		return f === '#REF!' ? { ...rest, f, v: '#REF!', t: 'e' } : { ...rest, f };
	}
}
