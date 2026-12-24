// What an entry needs to have a meaning: the sheet, the name or the table that it refers to. Where
// a version removed or renamed that, both have to come from the same version.
import type { MergeContext } from './merge-bundles';
import { parseKey, sheetName } from './merge-entries';
import { tableAround } from './merge-geometry';
import type { Moves } from './merge-moves';
import { type Mentions, namesSheet, namesWord } from './merge-refs';
import { changedTables, isRenamed, tableKeys, tableNames } from './merge-tables';
import { valuesAt } from './merge-walk';

/** Stands for a sheet as a whole among the keys of a group. */
export const whole = (id: string): string => `whole/${id}`;
export const wholeId = (key: string): string | undefined =>
	key.startsWith('whole/') ? key.slice('whole/'.length) : undefined;

export const isMissing = ({ versions }: MergeContext, id: string): boolean =>
	versions.some(({ sheets }) => !sheets.has(id));

export interface Removal {
	key: string;
	isNamed: (mentions: Mentions) => boolean;
}

/** Whether what a formula names in a sheet can be something else in another version. */
export function isRearranged(context: MergeContext, moves: Moves, id: string): boolean {
	return (
		moves.sheets.has(id) ||
		isMissing(context, id) ||
		changedTables(context, id).some((key) => isRenamed(context, key))
	);
}

/** Whether something names a sheet or a table in it. */
export function refersTo({ versions }: MergeContext, id: string) {
	const tables = new Set(
		versions.flatMap(({ sheets }) =>
			(sheets.get(id)?.sheet.tables ?? []).flatMap((table) => [table.displayName, table.name]),
		),
	);
	const isNamed = [namesSheet(sheetName(versions, id)), ...[...tables].map(namesWord)];
	return (mentions: Mentions): boolean => isNamed.some((test) => test(mentions));
}

/** The entries outside a sheet that refer to it. */
export function dependents(context: MergeContext, id: string): string[] {
	const { changes, mentions } = context;
	return mentions
		.naming(changes, refersTo(context, id), id)
		.filter((key) => changes.get(key) !== 'same');
}

/** A name or table that one version removed or renamed while the other wrote a use of it. */
export function brokenNames(context: MergeContext): { key: string; users: string[] }[] {
	const out: { key: string; users: string[] }[] = [];
	const { versions, changes, mentions } = context;
	for (const [key, change] of changes) {
		const { kind, name, id } = parseKey(key);
		if ((kind !== 'name' && kind !== 'tables') || change === 'same' || change === 'both') continue;
		if (id && isMissing(context, id)) continue;
		const own = change === 'mine' ? 1 : 2;
		const isGone = versions[0].entries.has(key) && !versions[own]!.entries.has(key);
		if (kind === 'name' ? !isGone : !isRenamed(context, key)) continue;
		const other = 3 - own;
		const words = kind === 'name' ? [name] : [...tableNames(context, key)];
		const users = [...changes.keys()].filter(
			(user) =>
				changes.get(user) !== change &&
				changes.get(user) !== 'same' &&
				words.some((word) => namesWord(word)(mentions.of(other, user))),
		);
		if (users.length) out.push({ key, users });
	}
	return out;
}

/** The sheets, names and tables that only one version removed or renamed. */
export function removals(context: MergeContext): Removal[] {
	const { versions, changes, sheetIds } = context;
	const removed = sheetIds.flatMap((id) => {
		const [base, ...others] = versions.map(({ sheets }) => sheets.has(id));
		return base && others.filter(Boolean).length === 1
			? [{ key: whole(id), isNamed: refersTo(context, id) }]
			: [];
	});
	for (const key of changes.keys()) {
		const { id, kind, name } = parseKey(key);
		if (id && isMissing(context, id)) continue;
		const isGone =
			kind === 'name' &&
			versions[0].entries.has(key) &&
			valuesAt(context.entries, key).includes(undefined);
		if (!isGone && !(kind === 'tables' && isRenamed(context, key))) continue;
		for (const word of kind === 'name' ? [name] : tableNames(context, key))
			removed.push({ key, isNamed: namesWord(word) });
	}
	return removed;
}

/** What a version can only have together with an entry: a table for its header, a name it uses. */
export function needs(context: MergeContext, key: string, removed: readonly Removal[]): string[] {
	const { changes, mentions, versions } = context;
	const { kind } = parseKey(key);
	if (wholeId(key) !== undefined) return [];
	const out: string[] = [];
	if (kind === 'tables') out.push(...tableKeys(context, key));
	if (kind === 'cells') {
		const table = tableAround(context, key);
		if (table && changes.has(table)) out.push(table);
	}
	for (const { key: other, isNamed } of removed)
		if (versions.some((_, at) => isNamed(mentions.of(at, key)))) out.push(other);
	return out.filter((other) => changes.get(other) !== 'same');
}
