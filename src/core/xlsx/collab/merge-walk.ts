// Decides entry by entry: what only one version changed is taken from it, and changes of both are
// combined where that needs no decision (a value and a format, two fields of one table).
import {
	mergeSnapshotValue,
	snapshotEqual,
	type SnapshotResolver,
} from '../../collab/merge-values';
import type { MergeSide } from '../../text/merge-overlap';
import { mergeCell } from './merge-cell';
import { type Entries, parseKey } from './merge-entries';
import { mergeNote } from './merge-notes';
import { xmlTagAttributes, xmlTagSpans } from '../../xml/tags';
import { isRecord } from './schema';

/** Which versions changed an entry. */
export type Change = 'mine' | 'theirs' | 'same' | 'both';

/** What a save writes by itself, or where a window stood: the stored version has the last word. */
const NO_EDIT =
	/^book\/(?:properties\.(?:modified|lastModifiedBy|application|appVersion|totalTime|revision|lastPrinted)|xml:(?:fileVersion|bookViews)|root:docProps\/thumbnail\b.*)$|^sheet\/[^/]+\/(?:props\/windowViews|kept\/source:sheetViews)$/u;

const OFFICE = 'http://schemas.microsoft.com/office/';
const isOfficeMarkup = (xml: string) =>
	[...xmlTagSpans(xml)].some(({ tag }) =>
		[...(xmlTagAttributes(tag.attributes) ?? [])].some(
			([name, value]) => /^xmlns(?::|$)/u.test(name) && value.startsWith(OFFICE),
		),
	);

/** An extension whose content is not from Office can mean anything, also for what others changed. */
export function isUnknownExtension(key: string, values: readonly unknown[]): boolean {
	if (!/^(?:sheet\/[^/]+\/ext\/|book\/ext:)/u.test(key)) return false;
	return values.some((xml) => typeof xml === 'string' && !isOfficeMarkup(xml));
}

const POSITION = new Set(['selection', 'topLeft']);
/** The place where a window stood is no edit; the other settings of a view are. */
const mergeView: SnapshotResolver = (base, local, remote, path, issues) => {
	if (!isRecord(local) || !isRecord(remote)) return undefined;
	const settings = (view: unknown) =>
		Object.fromEntries(
			Object.entries(isRecord(view) ? view : {}).filter(([key]) => !POSITION.has(key)),
		);
	const merged = mergeSnapshotValue(
		settings(base),
		settings(local),
		settings(remote),
		path,
		issues,
	);
	if (!isRecord(merged)) return { value: undefined };
	const position = Object.entries(remote).filter(([key]) => POSITION.has(key));
	return { value: { ...merged, ...Object.fromEntries(position) } };
};

/** The path that an issue names an entry with. */
export function issuePath(key: string): string {
	const { scope, id, kind, name } = parseKey(key);
	if (scope !== 'sheet') return key;
	return `xlsx:sheets/${id}/${kind}/${name}`;
}

export type EntryResult = { value: unknown } | { issue: string };

export function mergeEntry(
	key: string,
	base: unknown,
	mine: unknown,
	theirs: unknown,
): EntryResult {
	if (snapshotEqual(mine, theirs) || snapshotEqual(base, mine)) return { value: theirs };
	if (snapshotEqual(base, theirs)) return { value: mine };
	if (NO_EDIT.test(key)) return { value: theirs };
	const { kind, name } = parseKey(key);
	const path = issuePath(key);
	const resolve: SnapshotResolver | undefined =
		kind === 'cells'
			? mergeCell
			: kind === 'notes'
				? mergeNote
				: kind === 'props' && name === 'view'
					? mergeView
					: undefined;
	const issues: string[] = [];
	const value = mergeSnapshotValue(base, mine, theirs, path, issues, resolve);
	return issues.length ? { issue: issues[0]! } : { value };
}

export type ThreeEntries = readonly [Entries, Entries, Entries];

export const valuesAt = (entries: ThreeEntries, key: string) =>
	entries.map((own) => own.get(key)) as [unknown, unknown, unknown];

/** The entries in which the versions are not all the same, and who changed each. */
export function changedEntries(entries: ThreeEntries): Map<string, Change> {
	const [base, mine, theirs] = entries;
	const out = new Map<string, Change>();
	for (const key of new Set([...base.keys(), ...mine.keys(), ...theirs.keys()])) {
		const [b, l, r] = [base.get(key), mine.get(key), theirs.get(key)];
		const [isMine, isTheirs] = [!snapshotEqual(b, l), !snapshotEqual(b, r)];
		if (isMine && isTheirs) out.set(key, snapshotEqual(l, r) ? 'same' : 'both');
		else if (isMine || isTheirs) out.set(key, isMine ? 'mine' : 'theirs');
	}
	return out;
}

/** The merged entries, with the version decided for some of them. */
export function mergeEntries(
	entries: ThreeEntries,
	changes: ReadonlyMap<string, Change>,
	decided: ReadonlyMap<string, MergeSide>,
): { merged: Entries; issues: string[] } {
	const merged: Entries = new Map(entries[0]);
	const issues: string[] = [];
	for (const key of changes.keys()) {
		const [base, mine, theirs] = valuesAt(entries, key);
		const side = decided.get(key);
		const result = side
			? { value: side === 'mine' ? mine : theirs }
			: mergeEntry(key, base, mine, theirs);
		if ('issue' in result) issues.push(result.issue);
		else if (result.value === undefined) merged.delete(key);
		else merged.set(key, result.value);
	}
	return { merged, issues };
}
