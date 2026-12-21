// The named sheet views of a shared sheet (`props.views`, see settings.ts).
import type { NamedSheetView, Worksheet } from '../model';
import { isRange, isText } from './part-specs';
import { isRecord, jsonEqual } from './schema';
import { clone, isBool, isColumns, isInt, optional, small, type Setting } from './setting-checks';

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

const isViews = (raw: unknown): raw is NamedSheetView[] =>
	Array.isArray(raw) &&
	raw.length <= 256 &&
	new Set(raw.map((view) => isRecord(view) && view.id)).size === raw.length &&
	small(raw, 8_388_608) &&
	raw.every(
		(view) =>
			isRecord(view) &&
			isText(view.id, 64) &&
			!!view.id &&
			isText(view.name, 255) &&
			!!view.name &&
			Array.isArray(view.filters) &&
			view.filters.length <= 4096 &&
			view.filters.every(
				(filter) =>
					isRecord(filter) &&
					isText(filter.id, 64) &&
					(filter.tableId === undefined ? isRange(filter.range) : isInt(filter.tableId, 2 ** 31)) &&
					isColumns(filter.columns) &&
					optional(filter.sort, isViewSort),
			),
	);

/** The view as shared: its criteria, without the XML of the file it came from. */
const sharedView = ({ id, name, filters }: NamedSheetView) =>
	clone({
		id,
		name,
		filters: filters?.map((filter) => ({
			...filter,
			columns: filter.columns.map(({ sourceXml: _xml, ...column }) => column),
		})),
	});

const viewsLocked = (sheet: Worksheet) => sheet.preserved.has('source:lockedSheetViews');

export const SHEET_VIEWS: Setting = {
	key: 'views',
	additive: true,
	read: (sheet) =>
		viewsLocked(sheet)
			? undefined
			: sheet.namedSheetViews?.filter((view) => view.filters).map(sharedView),
	decode: (raw) => (isViews(raw) ? raw.map(sharedView) : undefined),
	put: (sheet, value) => {
		if (viewsLocked(sheet)) return;
		const local = sheet.namedSheetViews ?? [];
		const views = value as NamedSheetView[];
		sheet.namedSheetViews = [
			...views.map((view) => {
				const own = local.find(({ id }) => id === view.id);
				return own && jsonEqual(sharedView(own), view) ? own : view;
			}),
			...local.filter((own) => !own.filters && !views.some(({ id }) => id === own.id)),
		];
		sheet.namedViewsChanged = true;
	},
};
