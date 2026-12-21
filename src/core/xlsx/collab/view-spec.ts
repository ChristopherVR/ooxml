// The named sheet views of a shared sheet, one entry of `xlsx:views` per view, keyed by its id:
// views saved at the same time both stay, and undoing a save removes that view only. Which view is
// shown is each user's own, and a view the editor only preserves stays with the peer that read it.
// An entry can name a table or AutoFilter a collaborator removed at the same time, so what a peer
// keeps (and saves) is the entry matched to the sheet by `liveViewFilters`.
import type { NamedSheetView, Worksheet } from '../model';
import { liveViewFilters } from '../view-regions';
import { isViewColumns } from './filter-checks';
import { PartIds, type PrefixStore, writeKeyed } from './keyed';
import { isRange, isText } from './part-specs';
import { isRecord, jsonEqual } from './schema';
import { clone, isBool, isInt, isNum, optional, small } from './setting-checks';

const MAX_VIEWS = 256;

const isViewSort = (raw: unknown): boolean =>
	isRecord(raw) &&
	optional(raw.caseSensitive, isBool) &&
	Array.isArray(raw.levels) &&
	raw.levels.length > 0 &&
	raw.levels.length <= 64 &&
	raw.levels.every(
		(level) =>
			isRecord(level) &&
			isInt(level.offset, 16_383) &&
			optional(level.descending, isBool) &&
			optional(level.customList, (v) => isText(v, 8192)),
	);

const isView = (raw: unknown): raw is NamedSheetView =>
	isRecord(raw) &&
	isText(raw.id, 64) &&
	!!raw.id &&
	isText(raw.name, 255) &&
	!!raw.name.trim() &&
	Array.isArray(raw.filters) &&
	raw.filters.length <= 4096 &&
	raw.filters.every(
		(filter) =>
			isRecord(filter) &&
			isText(filter.id, 64) &&
			(filter.tableId === undefined ? isRange(filter.range) : isInt(filter.tableId, 2 ** 31)) &&
			isViewColumns(filter.columns) &&
			optional(filter.sort, isViewSort),
	) &&
	small(raw, 8_388_608);

/** The view as shared: its criteria, without the XML of the file it came from. */
const sharedView = ({ id, name, filters }: NamedSheetView): NamedSheetView =>
	clone({
		id,
		name,
		...(filters && {
			filters: filters.map((filter) => ({
				...filter,
				columns: filter.columns.map(({ sourceXml: _xml, ...column }) => column),
			})),
		}),
	});

const locked = (sheet: Worksheet): boolean => sheet.preserved.has('source:lockedSheetViews');

/** The view on the tables and AutoFilter the sheet has now; the same object when all are there. */
function liveView(sheet: Worksheet, view: NamedSheetView): NamedSheetView {
	const filters = view.filters && liveViewFilters(sheet, view.filters);
	return filters === view.filters
		? view
		: { id: view.id, name: view.name, ...(filters && { filters }) };
}

/** Writes the views the sheet can share where they differ from the room's. */
export function writeViews(sheet: Worksheet, store: PrefixStore, mint: () => string): void {
	if (locked(sheet)) return;
	const room = new Map(store.entries());
	const views = (sheet.namedSheetViews ?? []).filter((view) => view.filters);
	writeKeyed(
		store,
		views,
		new PartIds(),
		{
			encode: (view) => {
				const own = sharedView(view);
				const entry = room.get(view.id);
				const raw = isRecord(entry) ? entry.d : undefined;
				// A view shown here without a removed table keeps its entry: undoing the removal brings
				// the filter back.
				return isView(raw) && jsonEqual(sharedView(liveView(sheet, raw)), own) ? raw : own;
			},
			decode: () => undefined,
			fixedKey: (encoded) => (encoded as NamedSheetView).id,
		},
		mint,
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
 * AutoFilter. Without a `store` (a room that does not share them) only the latter. Returns whether
 * the list changed; a malformed entry is named to `refuse` and leaves the local view as it is.
 */
export function applyViews(
	sheet: Worksheet,
	store: PrefixStore | undefined,
	refuse?: (field: string) => void,
): boolean {
	if (locked(sheet)) return false;
	const local = sheet.namedSheetViews ?? [];
	const own = new Map(local.map((view) => [view.id, view]));
	let next = local;
	if (store) {
		const read: { i: number; view: NamedSheetView }[] = [];
		for (const [key, entry] of store.entries()) {
			const i = isRecord(entry) && isNum(entry.i, -1e9) ? entry.i : 0;
			const raw = isRecord(entry) ? entry.d : undefined;
			const valid = isView(raw) && raw.id === key;
			if (!valid) refuse?.('entry');
			const view = valid ? sharedView(raw) : own.get(key);
			if (view?.filters) read.push({ i, view });
		}
		read.sort((a, b) => a.i - b.i || (a.view.id < b.view.id ? -1 : 1));
		const shared = new Set(read.map(({ view }) => view.id));
		next = [
			...uniqueNames(read.slice(0, MAX_VIEWS).map(({ view }) => view)),
			...local.filter((view) => !view.filters && !shared.has(view.id)),
		];
	}
	next = next.map((view) => {
		const live = liveView(sheet, view);
		const known = own.get(view.id);
		return known && jsonEqual(sharedView(known), sharedView(live)) ? known : live;
	});
	if (next.length === local.length && next.every((view, i) => view === local[i])) return false;
	sheet.namedSheetViews = next;
	sheet.namedViewsChanged = true;
	return true;
}
