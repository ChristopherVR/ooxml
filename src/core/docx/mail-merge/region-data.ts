import type { MailMergeRecord } from './data-source';
import type { MergePicture } from './merge-pictures';

export type MergeValues = Readonly<Record<string, string | MergePicture>>;

export interface MergeRegionRecord {
	readonly values: MergeValues;
	/** A child list belongs to this occurrence of the parent. An empty list suppresses it. */
	readonly regions: MergeRegionData;
}

export interface MergeRegionData {
	readonly [name: string]: readonly (MergeValues | MergeRegionRecord)[];
}

export type RegionRows = (name: string, parent?: MailMergeRecord) => readonly MailMergeRecord[];

// Plain rows may themselves have columns named "regions" or "values".
function nested(row: MergeValues | MergeRegionRecord): row is MergeRegionRecord {
	return (
		Object.hasOwn(row, 'values') &&
		Object.hasOwn(row, 'regions') &&
		typeof row.values === 'object' &&
		row.values !== null &&
		!(row.values.bytes instanceof Uint8Array) &&
		typeof row.regions === 'object' &&
		row.regions !== null &&
		!(row.regions.bytes instanceof Uint8Array)
	);
}

/** Resolve on demand so a cyclic input cannot outlive the finite template.
 * Limit the expanded product, including repetitions of a shared child list. */
export function regionRecords(
	root: MergeRegionData,
	defaults: MailMergeRecord,
	read: (values: MergeValues) => MailMergeRecord,
) {
	const places = new Map<MailMergeRecord, { region: string; row: number }>();
	const children = new WeakMap<MailMergeRecord, MergeRegionData>();
	let cells = 0;
	const rowsFor: RegionRows = (name, parent) => {
		const local = parent && children.get(parent);
		const lists = local && Object.hasOwn(local, name) ? local : root;
		const rows = Object.hasOwn(lists, name) ? (lists[name] ?? []) : [];
		if (rows.length > 100_000 - places.size)
			throw new RangeError('Too many repeated merge records.');
		return rows.map((row, index) => {
			const group = nested(row);
			const record = { ...(parent ?? defaults), ...read(group ? row.values : row) };
			cells += Object.keys(record).length;
			if (cells > 2_000_000) throw new RangeError('Too many fields in repeated merge records.');
			if (group) children.set(record, row.regions);
			places.set(record, { region: name, row: index });
			return record;
		});
	};
	return { rowsFor, places };
}
