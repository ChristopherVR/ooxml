// The named sheet views of a shared sheet, one entry of `xlsx:views` per view, keyed by its id:
// views saved at the same time both stay, and undoing a save removes that view only. Which view is
// shown is each user's own, and a view the editor only preserves stays with the peer that read it.
// An entry can name a table or AutoFilter a collaborator removed at the same time, so what a peer
// keeps (and saves) is the entry matched to the sheet by `liveViewFilters`. A filter names its table
// by the key of the table's entry, since two tables added at once can take one id. An entry this
// build does not read (criteria of a later build, one too many) is left out and left alone.
import type {
	NamedSheetView,
	SheetViewFilter,
	SheetViewSortLevel,
	Table,
	Worksheet,
} from '../model';
import { liveViewFilters } from '../view-regions';
import { isViewColumns, isViewLevel } from './filter-checks';
import { PartIds, type PrefixStore, type WriteOptions, writeKeyed } from './keyed';
import { isRange } from './part-specs';
import { isRecord, jsonEqual } from './schema';
import { clone, isBool, isInt, isNum, isText, optional, small } from './setting-checks';

const MAX_VIEWS = 256;

const isGuid = (raw: unknown): raw is string =>
	typeof raw === 'string' &&
	/^\{[\dA-F]{8}-[\dA-F]{4}-[\dA-F]{4}-[\dA-F]{4}-[\dA-F]{12}\}$/i.test(raw);
/** Ids are GUIDs, compared without case: two that differ only in case are one view to a reader. */
const keyOf = (id: string): string => id.toUpperCase();

const isViewSort = (raw: unknown): boolean =>
	isRecord(raw) &&
	optional(raw.caseSensitive, isBool) &&
	Array.isArray(raw.levels) &&
	raw.levels.length > 0 &&
	raw.levels.length <= 64 &&
	raw.levels.every(
		(level) =>
			isRecord(level) &&
			isInt(level.offset ?? level.column, 16_383) &&
			(level.offset === undefined) === (level.sortBy !== undefined) &&
			optional(level.descending, isBool) &&
			optional(level.customList, (v) => isText(v, 8192)) &&
			isViewLevel(level),
	);

const isView = (raw: unknown): raw is NamedSheetView =>
	isRecord(raw) &&
	isGuid(raw.id) &&
	isText(raw.name, 255) &&
	!!raw.name.trim() &&
	Array.isArray(raw.filters) &&
	raw.filters.length <= 4096 &&
	raw.filters.every(
		(filter) =>
			isRecord(filter) &&
			isGuid(filter.id) &&
			optional(filter.table, (v) => isText(v, 128)) &&
			(filter.tableId === undefined ? isRange(filter.range) : isInt(filter.tableId, 2 ** 31)) &&
			isViewColumns(filter.columns) &&
			optional(filter.sort, isViewSort),
	) &&
	small(raw, 8_388_608);

/** A view of the room: a filter's `table` is the key of its table's entry. */
type SharedView = NamedSheetView & { filters: (SheetViewFilter & { table?: string })[] };

/**
 * A level that sorts by colour or icon names its column by `column` in the room. An editor released
 * before those levels only knows `offset`: without it, it leaves the view alone, where it would
 * otherwise sort by value and save that.
 */
type SharedLevel = Omit<SheetViewSortLevel, 'offset'> & { offset?: number; column?: number };

function renameLevels(view: NamedSheetView, shared: boolean): void {
	for (const { sort } of view.filters ?? []) {
		if (!sort) continue;
		sort.levels = (sort.levels as SharedLevel[]).map(({ offset, column, ...level }) => {
			const at = offset ?? column;
			return level.sortBy && shared ? { column: at, ...level } : { offset: at, ...level };
		}) as SheetViewSortLevel[];
	}
}

/** The view as compared and shared: its criteria, without the XML of the file it came from. */
const bare = ({ id, name, filters }: NamedSheetView): NamedSheetView =>
	clone({
		id: keyOf(id),
		name,
		...(filters && {
			filters: filters.map((filter) => ({
				...filter,
				columns: filter.columns.map(({ sourceXml: _xml, ...column }) => column),
			})),
		}),
	});

/** The entry of a view, or undefined when peers could not read it. */
function encodeView(sheet: Worksheet, view: NamedSheetView, tables: PartIds): unknown {
	const shared = bare(view);
	if (!shared.filters) return undefined;
	for (const filter of (shared as SharedView).filters) {
		const table = sheet.tables.find((entry) => entry.id === filter.tableId);
		const key = table && tables.byItem.get(table);
		if (key !== undefined) filter.table = key;
	}
	renameLevels(shared, true);
	return isView(shared) ? shared : undefined;
}

/** The view of an entry on this sheet, without the filters whose table or AutoFilter is gone. */
function decodeView(sheet: Worksheet, raw: SharedView, tables: PartIds): NamedSheetView {
	const view = bare(raw);
	renameLevels(view, false);
	for (const filter of (view as SharedView).filters) {
		const { table: key } = filter;
		delete filter.table;
		if (key === undefined || filter.tableId === undefined) continue;
		const table = tables.byKey.get(key) as Table | undefined;
		// No table has id 0, so a filter whose table is gone never finds another one.
		filter.tableId = table && sheet.tables.includes(table) ? table.id : 0;
	}
	return liveView(sheet, view);
}

interface Room {
	/** The entries this build reads, in order. */
	views: { key: string; raw: SharedView }[];
	/** The keys of the others. */
	unread: Set<string>;
}

function readRoom(store: PrefixStore): Room {
	const views: { key: string; raw: SharedView; i: number }[] = [];
	const unread = new Set<string>();
	for (const [key, entry] of store.entries()) {
		const raw = isRecord(entry) && isNum(entry.i, -1e9) ? entry.d : undefined;
		if (isView(raw) && keyOf(raw.id) === key)
			views.push({ key, raw: raw as SharedView, i: (entry as { i: number }).i });
		else unread.add(key);
	}
	views.sort((a, b) => a.i - b.i || (a.key < b.key ? -1 : 1));
	for (const { key } of views.splice(MAX_VIEWS)) unread.add(key);
	return { views, unread };
}

const locked = (sheet: Worksheet): boolean => sheet.preserved.has('source:lockedSheetViews');

/** The view on the tables and AutoFilter the sheet has now; the same object when all are there. */
function liveView(sheet: Worksheet, view: NamedSheetView): NamedSheetView {
	const filters = view.filters && liveViewFilters(sheet, view.filters);
	return filters === view.filters
		? view
		: { id: view.id, name: view.name, ...(filters && { filters }) };
}

/** Writes the views the sheet can share where they differ from the room's. */
export function writeViews(
	sheet: Worksheet,
	store: PrefixStore,
	tables: PartIds,
	options: WriteOptions,
): void {
	if (locked(sheet)) return;
	const { views, unread } = readRoom(store);
	const room = new Map(views.map(({ key, raw }) => [key, raw]));
	const written = new Set<string>();
	writeKeyed(
		store,
		sheet.namedSheetViews ?? [],
		new PartIds(),
		{
			encode: (view) => {
				const key = keyOf(view.id);
				if (unread.has(key) || written.has(key)) return undefined;
				written.add(key);
				const raw = room.get(key);
				// A view shown here without a removed table keeps its entry: undoing the removal brings
				// the filter back.
				return raw && jsonEqual(decodeView(sheet, raw, tables), bare(view))
					? raw
					: encodeView(sheet, view, tables);
			},
			decode: () => undefined,
			fixedKey: (encoded) => (encoded as NamedSheetView).id,
		},
		{ ...options, keep: unread },
	);
}

/** Two views saved at once can take one name; the later one is told apart the same everywhere. */
function uniqueNames(views: NamedSheetView[]): NamedSheetView[] {
	const names = new Set<string>();
	return views.map((view) => {
		let { name } = view;
		for (let n = 2; names.has(name.toLowerCase()); n++) name = `${view.name.slice(0, 248)} (${n})`;
		names.add(name.toLowerCase());
		return name === view.name ? view : { ...view, name };
	});
}

/**
 * Reads the shared views into the sheet and matches every view to the sheet's tables and
 * AutoFilter. Without a `store` (a room that does not share them) only the latter. Views the room
 * cannot say anything about stay: those it could not carry, those whose entry was not read (named
 * to `refuse`) and those in `keep`. Returns whether the list changed.
 */
export function applyViews(
	sheet: Worksheet,
	store: PrefixStore | undefined,
	tables: PartIds,
	keep?: ReadonlySet<unknown>,
	refuse?: (field: string) => void,
): boolean {
	if (locked(sheet)) return false;
	const local = sheet.namedSheetViews ?? [];
	const own = new Map(local.map((view) => [keyOf(view.id), view]));
	let next = local.map((view) => liveView(sheet, view));
	if (store) {
		const { views, unread } = readRoom(store);
		for (const _key of unread) refuse?.('entry');
		const shared = new Set(views.map(({ key }) => key));
		const kept = local.filter((view) => {
			const key = keyOf(view.id);
			if (shared.has(key)) return false;
			return unread.has(key) || keep?.has(view.id) || !encodeView(sheet, view, tables);
		});
		next = uniqueNames([
			...views.map(({ raw }) => decodeView(sheet, raw, tables)),
			...kept.map((view) => liveView(sheet, view)),
		]);
	}
	next = next.map((view) => {
		const known = own.get(keyOf(view.id));
		if (!known) return view;
		return jsonEqual(bare(known), bare(view)) ? known : { ...view, id: known.id };
	});
	if (next.length === local.length && next.every((view, i) => view === local[i])) return false;
	sheet.namedSheetViews = next;
	sheet.namedViewsChanged = true;
	return true;
}
