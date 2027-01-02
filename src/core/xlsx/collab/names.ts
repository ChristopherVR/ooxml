// Defined names in a shared workbook: keyed by scope (the sheet key, empty for workbook scope)
// and the lower-case name, so the same name added twice converges to one entry.
import type * as Y from 'yjs';
import { type DefinedName, NAME_EXTRA_ATTRIBUTES, type Workbook, type Worksheet } from '../model';
import { isNameText } from '../name-text';
import { attempt } from '../share/checks';
import type { SheetFormulas } from './sheet-formulas';
import { isRecord, setIfChanged } from './schema';
import { isText, optional } from './setting-checks';

export interface NameEntry {
	n: string;
	f: string;
	/** Sheet key of a sheet-scoped name. */
	k?: string;
	h?: 1;
	c?: string;
	/** Attributes the model keeps without interpreting them (see `DefinedName.extra`). */
	x?: Record<string, string>;
}

export const nameKey = (name: string, sheetKey: string | undefined): string =>
	`${sheetKey ?? ''}!${name.toLowerCase()}`;

/**
 * The entry of a name if a file can hold it: a name that reads as a cell, or has characters XML
 * cannot carry, would have Excel repair every file saved from the room.
 */
function checked(raw: unknown, key: string): NameEntry | undefined {
	return isRecord(raw) &&
		isNameText(raw.n) &&
		isText(raw.f, 8192) &&
		optional(raw.k, isText) &&
		optional(raw.c, isText) &&
		key === nameKey(raw.n, raw.k as string | undefined)
		? (raw as unknown as NameEntry)
		: undefined;
}

/** The entry of a name with the key it has; undefined when the name has to stay with this peer. */
function entryOf(name: DefinedName, scope: string | undefined): [string, NameEntry] | undefined {
	const entry: NameEntry = { n: name.name, f: name.formula };
	if (scope !== undefined) entry.k = scope;
	if (name.hidden) entry.h = 1;
	if (name.comment !== undefined) entry.c = name.comment;
	if (name.extra) entry.x = { ...name.extra };
	const key = nameKey(name.name, scope);
	return checked(entry, key) && [key, entry];
}

/**
 * Writes every defined name; names whose sheet is not shared are skipped, and an entry this build
 * does not read is left as it is.
 */
export function writeNames(
	names: Y.Map<unknown>,
	list: readonly DefinedName[],
	sheetKeyAt: (index: number) => string | undefined,
	formulas: SheetFormulas,
): void {
	const keys = new Set<string>();
	for (const name of list) {
		const scope = name.localSheet === undefined ? undefined : sheetKeyAt(name.localSheet);
		if (name.localSheet !== undefined && scope === undefined) continue;
		const [key, entry] = entryOf(name, scope) ?? [];
		if (key === undefined || !entry) continue;
		keys.add(key);
		setIfChanged(names, key, formulas.write(entry, names.get(key)));
	}
	for (const key of [...names.keys()])
		if (!keys.has(key) && checked(names.get(key), key)) names.delete(key);
}

/** Restoring one sheet must leave workbook names and names on other sheets alone. */
export function restoreSheetNames(
	names: Y.Map<unknown>,
	list: readonly DefinedName[],
	index: number,
	key: string,
): void {
	for (const name of list) {
		if (name.localSheet !== index) continue;
		const entry = entryOf(name, key);
		if (entry) setIfChanged(names, ...entry);
	}
}

/** Reads the defined names; names scoped to a sheet that no longer exists are dropped. */
export function readNames(
	names: Y.Map<unknown>,
	sheetIndexOf: (key: string) => number | undefined,
	formulas: SheetFormulas,
	refuse?: () => void,
): DefinedName[] {
	const out: DefinedName[] = [];
	for (const key of [...names.keys()].sort()) {
		const raw = attempt(() => checked(formulas.read(names.get(key)), key));
		if (!raw) {
			refuse?.();
			continue;
		}
		const name: DefinedName = { name: raw.n, formula: raw.f };
		if (raw.k !== undefined) {
			const index = sheetIndexOf(raw.k);
			if (index === undefined) continue;
			name.localSheet = index;
		}
		if (raw.h === 1) name.hidden = true;
		if (raw.c !== undefined) name.comment = raw.c;
		const extra: Record<string, string> = {};
		// Each of them becomes an attribute of that name in the file.
		for (const attribute of isRecord(raw.x) ? NAME_EXTRA_ATTRIBUTES : []) {
			const value = raw.x?.[attribute];
			if (isText(value)) extra[attribute] = value;
		}
		if (Object.keys(extra).length) name.extra = extra;
		out.push(name);
	}
	return out;
}

/**
 * The names of this peer that the room cannot carry, for the sheets as they are now; `before` is
 * the list their sheet indexes are from. A name of the room goes before one of these.
 */
export function ownNames(
	{ definedNames, sheets }: Workbook,
	before: readonly Worksheet[],
	shared: readonly DefinedName[],
): DefinedName[] {
	const id = (name: DefinedName) => nameKey(name.name, name.localSheet?.toString());
	const taken = new Set(shared.map(id));
	return definedNames.flatMap((name) => {
		if (entryOf(name, undefined)) return [];
		if (name.localSheet === undefined) return taken.has(id(name)) ? [] : [name];
		const sheet = before[name.localSheet];
		const own = { ...name, localSheet: sheet ? sheets.indexOf(sheet) : -1 };
		return own.localSheet < 0 || taken.has(id(own)) ? [] : [own];
	});
}
