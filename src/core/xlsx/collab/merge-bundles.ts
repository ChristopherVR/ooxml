// Entries that only make sense together: a slicer with the cache it filters, a PivotTable with its
// cache and its cells, a filter with the rows it hides.
import type { MergeOverlap } from '../../text/merge-overlap';
import { parseAddress, rangeContains } from '../address';
import { isRecord } from './schema';
import { parseKey, sheetKey, type VersionEntries } from './merge-entries';
import type { MentionIndex } from './merge-refs';
import { isPivotChartRole, roleMentions } from './merge-roles';
import { type Change, valuesAt, type ThreeEntries } from './merge-walk';

export interface Bundle {
	keys: string[];
	/**
	 * Has to come from one version even where each version changed another entry of it. A bundle
	 * without this only grows a choice for one entry to the ones that go with it.
	 */
	isWhole: boolean;
}

const EXTENDED_RULES: [RegExp, string][] = [
	[/<(?:\w+:)?conditionalFormattings\b/u, 'conditionalFormats'],
	[/<(?:\w+:)?dataValidations\b/u, 'dataValidations'],
];

export interface MergeContext {
	versions: readonly [VersionEntries, VersionEntries, VersionEntries];
	entries: ThreeEntries;
	/** Every entry in which the versions differ. */
	changes: ReadonlyMap<string, Change>;
	/** The same by the sheet they belong to; '' for the workbook. */
	bySheet: ReadonlyMap<string, readonly string[]>;
	mentions: MentionIndex;
	sheetIds: readonly string[];
	/** The decision on the macros and the custom ribbon, where the versions conflict. */
	macros?: MergeOverlap;
}

function sheetBundles(context: MergeContext, id: string): Bundle[] {
	const { versions, entries, changes } = context;
	const out: Bundle[] = [];
	const add = (isWhole: boolean, ...keys: string[]) => out.push({ keys, isWhole });
	const at = (kind: string, name: string) => sheetKey(id, kind, name);
	const own = context.bySheet.get(id) ?? [];
	const states = versions.flatMap(({ sheets }) => sheets.get(id) ?? []);
	const roles = ['drawing', 'other', 'print'].map((name) => at('role', name));

	const filtered = own.filter((key) => {
		if (parseKey(key).kind !== 'rows') return false;
		const [a, b, c] = valuesAt(entries, key).map((row) => isRecord(row) && row.filtered);
		return a !== b || a !== c;
	});
	// The rows that the filter of a table hides belong to the table.
	const inTables = new Map<string, string[]>();
	for (const { id: table, range } of states.flatMap(({ sheet }) => sheet.tables))
		inTables.set(String(table), [
			...(inTables.get(String(table)) ?? []),
			...filtered.filter((key) => {
				const row = Number(parseKey(key).name) - 1;
				return row > range.start.row && row <= range.end.row;
			}),
		]);
	const hidden = new Set([...inTables.values()].flat());
	add(
		false,
		at('props', 'autoFilter'),
		at('props', 'sortState'),
		at('kept', 'source:autoFilter'),
		`name/${id}/_xlnm._filterdatabase`,
		...filtered.filter((key) => !hidden.has(key)),
	);
	for (const [table, rows] of inTables) add(false, at('tables', table), ...rows);
	add(
		false,
		at('props', 'pageSetup'),
		at('props', 'printOptions'),
		...['pageMargins', 'pageSetup', 'headerFooter'].map((name) => at('kept', `source:${name}`)),
		at('role', 'print'),
		`name/${id}/_xlnm.print_area`,
	);
	add(false, at('props', 'tabColor'), at('kept', 'source:sheetPr'));
	add(false, at('props', 'protection'), at('kept', 'source:sheetProtection'));
	add(
		false,
		...['format', 'defaultRowHeight', 'defaultColWidth'].map((name) => at('props', name)),
		at('kept', 'source:sheetFormatPr'),
	);
	for (const key of own) {
		if (parseKey(key).kind !== 'ext') continue;
		const values = valuesAt(entries, key).filter((xml) => typeof xml === 'string');
		for (const [pattern, field] of EXTENDED_RULES)
			if (values.some((xml) => pattern.test(xml))) add(true, key, at('props', field));
	}
	if (states.some(({ sheet }) => sheet.carriedSheet)) add(true, at('self', ''), ...roles);
	if (states.some(({ roles: { isJoined } }) => isJoined)) add(true, roles[0]!, roles[1]!);
	if (states.some(({ roles: { hasPivots } }) => hasPivots) && changes.has(roles[1]!)) {
		const areas = states.flatMap(({ sheet }) =>
			[...(sheet.pivotTables ?? []), ...(sheet.carriedPivots ?? [])].map(
				({ location }) => location,
			),
		);
		const cells = own.filter((key) => {
			const { kind, name } = parseKey(key);
			const place = kind === 'cells' ? parseAddress(name) : undefined;
			return !!place && areas.some((area) => rangeContains(area, place));
		});
		const isRule = states.some(({ sheet }) =>
			sheet.conditionalFormats.some(({ rules }) => rules.some(({ pivot }) => pivot !== undefined)),
		);
		add(true, roles[1]!, ...cells, ...(isRule ? [at('props', 'conditionalFormats')] : []));
	}
	return out;
}

/** The bundles in which something changed. */
export function bundlesOf(context: MergeContext): Bundle[] {
	const { versions, entries, changes, mentions, sheetIds } = context;
	const out = sheetIds.flatMap((id) => sheetBundles(context, id));
	const add = (isWhole: boolean, ...keys: string[]) => out.push({ keys, isWhole });
	const rolesWhere = (
		name: 'drawing' | 'other',
		test: (version: VersionEntries, id: string) => boolean,
	) =>
		sheetIds
			.filter((id) => versions.some((version) => version.sheets.has(id) && test(version, id)))
			.map((id) => sheetKey(id, 'role', name));

	add(false, 'book/defaultStyle', 'book/style:Normal');
	if (changes.has('book/slicers')) {
		const hasSlicers = (version: VersionEntries, id: string) =>
			version.sheets.get(id)!.roles.hasSlicers;
		add(
			true,
			'book/slicers',
			...rolesWhere('drawing', hasSlicers),
			...rolesWhere('other', hasSlicers),
		);
	}
	for (const key of changes.keys()) {
		if (!key.startsWith('book/pivotCache:')) continue;
		const part = key.slice('book/pivotCache:'.length);
		add(
			true,
			key,
			...rolesWhere('other', (version, id) => version.sheets.get(id)!.roles.other.parts.has(part)),
			...rolesWhere('drawing', (version, id) =>
				isPivotChartRole(version.own, version.sheets.get(id)!.roles.drawing),
			),
		);
	}
	if (changes.has('book/links'))
		add(true, 'book/links', ...mentions.naming(changes, ({ isExternal }) => isExternal));
	if (changes.has('book/connections'))
		add(
			true,
			'book/connections',
			...[...changes.keys()].filter(
				(key) =>
					parseKey(key).kind === 'tables' &&
					valuesAt(entries, key).some((table) => isRecord(table) && 'query' in table),
			),
			...rolesWhere('other', ({ own, sheets }, id) =>
				roleMentions(own, sheets.get(id)!.roles.other, (xml) => xml.includes('connectionId')),
			),
		);
	if (changes.has('book/rich'))
		add(
			true,
			'book/rich',
			...[...changes.keys()].filter(
				(key) =>
					parseKey(key).kind === 'cells' &&
					valuesAt(entries, key).some((cell) => isRecord(cell) && 'x' in cell),
			),
		);
	return out
		.map(({ keys, isWhole }) => ({
			isWhole,
			keys: [...new Set(keys)].filter((key) => changes.has(key)),
		}))
		.filter(({ keys }) => keys.length > 1);
}
