// What the entry of a slicer or timeline in a room has to be before this peer draws it.
import { hasNonXml } from '../write/xml-out';
import type { DrawingAnchor, SlicerFrameObject } from '../model';
import { isNameText } from '../name-text';
import { isRecord } from './schema';
import {
	type Checks,
	every,
	isBool,
	isInt,
	isNum,
	isText,
	oneOf,
	optional,
	pass,
} from './setting-checks';

const MAX_REPORTS = 1024;

/** What the entry of a slicer or timeline says of its cache. */
export interface SharedCache {
	name: string;
	field: string;
	/** `${sheet key}/${table key}` and the id of the column. */
	table?: string;
	column?: number;
	/** The PivotTables, as `${sheet key}/${PivotTable key}`, and the identity of their cache. */
	pivots?: string[];
	id?: number;
	[setting: string]: unknown;
}
export interface SharedFrame {
	kind: SlicerFrameObject['kind'];
	name: string;
	anchor: DrawingAnchor;
	view: Record<string, unknown>;
	cache: SharedCache;
}

/** Text an XML attribute can hold. */
const isLabel = (v: unknown, max = 255): v is string => isText(v, max) && !hasNonXml(v);
const isName = (v: unknown): v is string => isLabel(v) && v.trim() !== '';

const SLICER_VIEW: Checks = {
	caption: isLabel,
	style: isLabel,
	columnCount: (v) => isInt(v, 20_000) && v >= 1,
	rowHeight: (v) => isNum(v, 1, 9_144_000),
	showCaption: isBool,
	lockedPosition: isBool,
	level: (v) => isInt(v, 65_535),
};
const TIMELINE_VIEW: Checks = {
	caption: isLabel,
	style: isLabel,
	showHeader: isBool,
	showSelectionLabel: isBool,
	showTimeLevel: isBool,
	showHorizontalScrollbar: isBool,
	level: (v) => isInt(v, 3),
	selectionLevel: (v) => isInt(v, 3),
};
export const SLICER_CACHE: Checks = {
	sortOrder: oneOf('ascending', 'descending'),
	customListSort: isBool,
	showMissing: isBool,
	hideNoData: isBool,
	crossFilter: oneOf('showItemsWithDataAtTop', 'showItemsWithNoData', 'none'),
};

export const viewChecks = (kind: SharedFrame['kind']): Checks =>
	kind === 'slicer' ? SLICER_VIEW : TIMELINE_VIEW;

/** The settings `checks` names, of a view or cache. */
export function settings(source: object, checks: object): Record<string, unknown> {
	const from = source as Record<string, unknown>;
	const out: Record<string, unknown> = {};
	for (const key of Object.keys(checks)) if (from[key] !== undefined) out[key] = from[key];
	return out;
}

const MAX_OFFSET = 1e9;
const isMarker = (raw: unknown): boolean =>
	isRecord(raw) &&
	isInt(raw.row, 1_048_575) &&
	isInt(raw.col, 16_383) &&
	isNum(raw.colOffset, -MAX_OFFSET, MAX_OFFSET) &&
	isNum(raw.rowOffset, -MAX_OFFSET, MAX_OFFSET);
const isAnchor = (raw: unknown): raw is DrawingAnchor =>
	isRecord(raw) &&
	isMarker(raw.from) &&
	optional(raw.to, isMarker) &&
	optional(raw.ext, (v) => isRecord(v) && isNum(v.cx) && isNum(v.cy));

const isRef = (v: unknown): v is string => isText(v, 256) && v.indexOf('/') > 0;

export function isSharedFrame(raw: unknown): raw is SharedFrame {
	if (!isRecord(raw) || (raw.kind !== 'slicer' && raw.kind !== 'timeline')) return false;
	const { kind, view, cache } = raw;
	if (!isName(raw.name) || !isAnchor(raw.anchor) || !isRecord(view) || !isRecord(cache))
		return false;
	if (!pass(view, viewChecks(kind))) return false;
	// The cache name is also a defined name of the workbook.
	if (!isNameText(cache.name)) return false;
	if (!isLabel(cache.field, 1024)) return false;
	const known = ['name', 'field', 'table', 'column', 'pivots', 'id'];
	if (!pass(cache, kind === 'slicer' ? SLICER_CACHE : {}, known)) return false;
	if (cache.table !== undefined)
		return (
			kind === 'slicer' &&
			isRef(cache.table) &&
			isInt(cache.column, 2 ** 31) &&
			cache.pivots === undefined
		);
	return (
		every(cache.pivots, MAX_REPORTS, isRef) &&
		(cache.pivots as unknown[]).length > 0 &&
		isInt(cache.id, 2 ** 32 - 1)
	);
}
