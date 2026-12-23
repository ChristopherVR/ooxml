// Checks of the filter criteria, sorts and differential formats a peer wrote. Everything the
// writer reads from them is checked here, so a value of a room can never stop a save.
import { isRange } from './part-specs';
import { isRecord } from './schema';
import { every, isBool, isInt, isNum, isText, optional, small } from './setting-checks';

/** An enumeration's token. A file can name one this build does not know, which stays as it is. */
const isToken = (raw: unknown): boolean => typeof raw === 'string' && /^\w{1,32}$/.test(raw);
const isAny = (raw: unknown): boolean => isNum(raw, -1e308, 1e308);

/** An icon of a set: the first digit of its name says how many it has, and "NoIcons" has one. */
const isIcon = (set: unknown, id: unknown): boolean =>
	optional(id, (v) => isInt(v, (Number(String(set ?? 3)[0]) || 1) - 1));

const isColor = (raw: unknown): boolean =>
	isRecord(raw) &&
	optional(raw.rgb, (v) => typeof v === 'string' && /^(?:[\da-f]{2}){3,4}$/i.test(v)) &&
	optional(raw.theme, (v) => isInt(v, 1024)) &&
	optional(raw.tint, isAny) &&
	optional(raw.indexed, (v) => isInt(v, 65_535)) &&
	optional(raw.auto, isBool);

const isFont = (raw: unknown): boolean =>
	isRecord(raw) &&
	optional(raw.name, (v) => isText(v, 255)) &&
	optional(raw.size, isNum) &&
	['bold', 'italic', 'strike'].every((key) => optional(raw[key], isBool)) &&
	['underline', 'vertAlign', 'scheme'].every((key) => optional(raw[key], isToken)) &&
	optional(raw.family, isNum) &&
	optional(raw.color, isColor);

const isFill = (raw: unknown): boolean =>
	isRecord(raw) &&
	(raw.type === 'pattern'
		? isToken(raw.pattern) && optional(raw.fgColor, isColor) && optional(raw.bgColor, isColor)
		: raw.type === 'gradient' &&
			isToken(raw.gradient) &&
			['degree', 'left', 'right', 'top', 'bottom'].every((key) => optional(raw[key], isAny)) &&
			every(
				raw.stops,
				256,
				(stop) => isRecord(stop) && isAny(stop.position) && isColor(stop.color),
			));

const isEdge = (raw: unknown): boolean =>
	isRecord(raw) && isToken(raw.style) && optional(raw.color, isColor);

const isBorder = (raw: unknown): boolean =>
	isRecord(raw) &&
	['left', 'right', 'top', 'bottom', 'diagonal'].every((key) => optional(raw[key], isEdge)) &&
	optional(raw.diagonalUp, isBool) &&
	optional(raw.diagonalDown, isBool);

/** A differential format, as colour filters and colour sorts carry it. */
const isDxf = (raw: unknown): boolean =>
	isRecord(raw) &&
	optional(raw.font, isFont) &&
	optional(raw.fill, isFill) &&
	optional(raw.border, isBorder) &&
	optional(raw.numFmt, (v) => isText(v, 1024));

const isDateGroup = (raw: unknown): boolean =>
	isRecord(raw) &&
	isInt(raw.year, 65_535) &&
	['month', 'day', 'hour', 'minute', 'second'].every((key) =>
		optional(raw[key], (v) => isInt(v, 65_535)),
	) &&
	isToken(raw.grouping);

const CRITERIA: Record<string, (raw: unknown) => boolean> = {
	values: (raw) => every(raw, 1_048_576, isText),
	blank: isBool,
	dateGroups: (raw) => every(raw, 1_048_576, isDateGroup),
	custom: (raw) =>
		isRecord(raw) &&
		optional(raw.and, isBool) &&
		every(raw.conditions, 2, (c) => isRecord(c) && isToken(c.operator) && isText(c.value)),
	top10: (raw) =>
		isRecord(raw) &&
		isBool(raw.top) &&
		isBool(raw.percent) &&
		isAny(raw.value) &&
		optional(raw.filterValue, isAny),
	dynamic: (raw) =>
		isRecord(raw) &&
		isToken(raw.type) &&
		optional(raw.value, isAny) &&
		optional(raw.maxValue, isAny),
	color: (raw) =>
		isRecord(raw) &&
		isBool(raw.cellColor) &&
		optional(raw.dxfId, (v) => isInt(v, 2 ** 31)) &&
		optional(raw.style, isDxf),
	icon: (raw) => isRecord(raw) && isText(raw.iconSet, 64) && isIcon(raw.iconSet, raw.iconId),
	hiddenButton: isBool,
};

/** The columns of a filter: each offset once, with criteria the writer can write. */
export const isColumns = (columns: unknown): columns is Record<string, unknown>[] =>
	every(
		columns,
		16_384,
		(c) =>
			isRecord(c) &&
			isInt(c.offset, 16_383) &&
			c.sourceXml === undefined &&
			Object.entries(CRITERIA).every(([key, check]) => optional(c[key], check)),
	) &&
	new Set((columns as { offset: number }[]).map(({ offset }) => offset)).size ===
		(columns as unknown[]).length &&
	small(columns, 4_194_304);

/**
 * The columns of a view's filter. Unlike a sheet's, one without criteria has no XML of its own to
 * fall back on, and a colour carries its format, since a `dxfId` means nothing to another peer.
 */
export const isViewColumns = (columns: unknown): boolean =>
	isColumns(columns) &&
	columns.every(
		(c) =>
			(!isRecord(c.color) || isRecord(c.color.style)) &&
			(c.values !== undefined ||
				c.blank === true ||
				(Array.isArray(c.dateGroups) && c.dateGroups.length > 0) ||
				(isRecord(c.custom) && Array.isArray(c.custom.conditions) && !!c.custom.conditions[0]) ||
				[c.top10, c.dynamic, c.color, c.icon, c.hiddenButton || undefined].some(
					(value) => value !== undefined,
				)),
	);

/** What a level of a view's sort orders by. A colour level carries its format, as a filter does. */
export const isViewLevel = (level: Record<string, unknown>): boolean => {
	const { sortBy, style, iconSet, iconId } = level;
	const colored = sortBy === 'cellColor' || sortBy === 'fontColor';
	if (sortBy !== undefined && sortBy !== 'icon' && !colored) return false;
	return (
		(colored ? isDxf(style) : style === undefined) &&
		(sortBy === 'icon' || (iconSet === undefined && iconId === undefined)) &&
		optional(iconSet, (v) => isText(v, 64)) &&
		isIcon(iconSet, iconId)
	);
};

/** A saved sort of a sheet or filter. */
export const isSort = (raw: unknown): boolean =>
	isRecord(raw) &&
	isRange(raw.range) &&
	optional(raw.columnSort, isBool) &&
	optional(raw.caseSensitive, isBool) &&
	every(
		raw.conditions,
		64,
		(c) =>
			isRecord(c) &&
			isRange(c.ref) &&
			optional(c.descending, isBool) &&
			optional(c.sortBy, isToken) &&
			optional(c.customList, (v) => isText(v, 32_767)) &&
			optional(c.dxfId, (v) => isInt(v, 2 ** 31)) &&
			optional(c.style, isDxf) &&
			optional(c.iconSet, (v) => isText(v, 64)) &&
			isIcon(c.iconSet, c.iconId),
	) &&
	small(raw, 262_144);
