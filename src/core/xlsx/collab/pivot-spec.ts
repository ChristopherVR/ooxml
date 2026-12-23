// PivotTables as keyed entries of `xlsx:pivots` (see keyed.ts): minted key -> the whole
// PivotTable (definition, layout, filters, groups and the cached source fields and records), last
// writer wins per PivotTable. The output cells travel as ordinary cells, so peers see what the
// author's refresh wrote. Part names and the cache id belong to one peer's package and are never
// shared; a PivotTable a peer does not have is written as new parts on its save. A PivotTable
// `pivotShareable` refuses (too large, or a timeline and a date filter on one field, which older
// releases cannot save) is not shared: it stays on its own peer.
import { parseAddress, rangeContains } from '../address';
import type { CellValue, DrawnRange, PivotTable } from '../model';
import { PIVOT_AGGREGATES } from '../pivot/aggregates';
import { keepsCache } from '../pivot/cache-data';
import { pivotOutputMixed } from '../pivot/output-marks';
import { MAX_SHARED_PIVOT_CHARS, pivotShareable, sharedPivotForm } from '../pivot/share-limit';
import { nameOf, type PartSpec } from './keyed';
import { isRecord, jsonEqual } from './schema';
import {
	type Checks,
	clone,
	every,
	isArea,
	isBool,
	isInt,
	isNum,
	isText,
	oneOf,
	optional,
	shape,
} from './setting-checks';
import { asShared } from './shown-as';

const MAX_FIELDS = 16_384;
const MAX_RECORDS = 1_048_576;

function isCellValue(value: unknown): value is CellValue {
	if (value === null || typeof value === 'string' || typeof value === 'boolean') return true;
	if (typeof value === 'number') return Number.isFinite(value);
	return isRecord(value) && typeof value.error === 'string' && value.error.length <= 16;
}

const isAggregate = oneOf(...PIVOT_AGGREGATES);

/** Room for a field derived from another one (`Months (Date)`). */
const isField = (raw: unknown): boolean => isText(raw, 1024);
const isDateRange = (raw: unknown): boolean =>
	isRecord(raw) &&
	isField(raw.field) &&
	isNum(raw.start, -1e308, 1e308) &&
	isNum(raw.end, -1e308, 1e308);

/** The filters, which slicers, timelines and the check of what a room carries read as they are. */
const areFilters = (raw: Record<string, unknown>): boolean =>
	optional(raw.dateFilter, isDateRange) &&
	optional(raw.moreDateFilters, (v) => every(v, MAX_FIELDS, isDateRange)) &&
	optional(raw.dateFields, (v) => every(v, MAX_FIELDS, isField)) &&
	optional(raw.itemFilters, (v) =>
		every(
			v,
			MAX_FIELDS,
			(entry) =>
				isRecord(entry) && isField(entry.field) && every(entry.hidden, MAX_RECORDS, isCellValue),
		),
	) &&
	optional(raw.condition, isCondition) &&
	optional(raw.moreConditions, listOf(isCondition)) &&
	optional(raw.slicerCacheId, (v) => isInt(v, 2 ** 32 - 1));

type Drawings = NonNullable<PivotTable['drawn']>;
/** Transactions a report remembers: enough for what two people change before they hear of it. */
const MAX_DRAWN = 32;
const isDrawn = (raw: unknown): boolean =>
	Array.isArray(raw) && raw.length === 3 && raw.every((n) => isInt(n, Number.MAX_SAFE_INTEGER));
const areDrawings = (raw: unknown): boolean =>
	isRecord(raw) && isInt(raw.cells, Number.MAX_SAFE_INTEGER) && every(raw.by, MAX_DRAWN, isDrawn);

const isAny = (raw: unknown): boolean => isNum(raw, -1e308, 1e308);
/** An object with all of these fields, and with those of `more` that are there of their type. */
const needs = (checks: Checks, more: Checks = {}): ((raw: unknown) => boolean) => {
	const isShape = shape({ ...checks, ...more });
	const names = Object.keys(checks);
	return (raw) => isShape(raw) && names.every((name) => isRecord(raw) && raw[name] !== undefined);
};
const listOf =
	(check: (raw: unknown) => boolean) =>
	(raw: unknown): boolean =>
		every(raw, MAX_FIELDS, check);
const isTextMap = (raw: unknown): boolean =>
	isRecord(raw) && Object.values(raw).every((text) => optional(text, isText));

/**
 * The layout, the axes, the groups and the captions. The engine that lays a report out refuses the
 * combinations that have no result; what it reads has its type.
 */
const LAYOUT: Checks = {
	layout: oneOf('tabular', 'compact', 'outline'),
	subtotalPosition: oneOf('top', 'bottom'),
	valuesAxis: oneOf('columns', 'rows'),
	valuesPosition: (raw) => isInt(raw, MAX_FIELDS) || oneOf('last', 'between', 'first')(raw),
	subtotals: isBool,
	repeatLabels: isBool,
	date1904: isBool,
	secondRowField: isField,
	columnField: isField,
	moreRowFields: listOf(isField),
	moreColumnFields: listOf(isField),
	valueNumberFormat: isText,
	additionalValues: listOf(
		needs({ field: isField, aggregate: isAggregate, caption: isText }, { numberFormat: isText }),
	),
	pageFilter: needs({ field: isField }, { item: isCellValue }),
	fieldSubtotals: listOf(needs({ field: isField, functions: listOf(isAggregate) })),
	fieldGroups: listOf(needs({ field: isField, start: isAny, end: isAny, by: isAny })),
	dateGroups: listOf(
		needs(
			{ field: isField, by: listOf((unit) => isText(unit, 32)) },
			{
				start: isAny,
				end: isAny,
				days: isAny,
				localized: (raw) =>
					isRecord(raw) &&
					Object.values(raw).every((names) =>
						optional(
							names,
							needs({ name: isText, labels: (labels) => every(labels, MAX_RECORDS, isText) }),
						),
					),
			},
		),
	),
	dateFormats: listOf(needs({ field: isField, numberFormat: isText })),
	itemNames: (raw) =>
		every(raw, MAX_RECORDS, needs({ field: isField, item: isCellValue, name: isText })),
	calculatedField: needs({ name: isText, field: isField, factor: isAny, caption: isText }),
	formulaFields: listOf(needs({ name: isText, formula: isText })),
	calculatedItems: listOf(
		needs(
			{ field: isField, name: isText, formula: isText },
			{
				overrides: listOf(
					needs({ when: listOf(needs({ field: isField, item: isCellValue })), formula: isText }),
				),
			},
		),
	),
	captions: (raw) =>
		isRecord(raw) &&
		Object.entries(raw).every(([key, text]) =>
			optional(text, key === 'functions' || key === 'aggregates' ? isTextMap : isText),
		),
	display: shape({
		rowGrandTotals: isBool,
		colGrandTotals: isBool,
		showHeaders: isBool,
		showDrill: isBool,
		blankRows: isBool,
		collapsed: isBool,
		style: shape({
			name: isText,
			showRowHeaders: isBool,
			showColHeaders: isBool,
			showRowStripes: isBool,
			showColStripes: isBool,
		}),
	}),
};
const hasLayout = shape(LAYOUT);
const isCondition = needs(
	{ kind: isText },
	{
		field: isField,
		value: (raw) => isText(raw) || isAny(raw),
		value2: (raw) => isText(raw) || isAny(raw),
		measure: (raw) => isInt(raw, MAX_FIELDS),
		bottom: isBool,
		wholeDay: isBool,
	},
);

/** The shape every PivotTable needs. */
function isPivot(raw: Record<string, unknown>): boolean {
	const { fields, records } = raw;
	return (
		isText(raw.name, 255) &&
		isText(raw.source, 1024) &&
		raw.source !== '' &&
		isText(raw.rowField, 255) &&
		isText(raw.valueField, 255) &&
		isText(raw.valueCaption, 255) &&
		isAggregate(raw.aggregate) &&
		isArea(raw.location) &&
		Array.isArray(fields) &&
		fields.length <= MAX_FIELDS &&
		fields.every((field) => isText(field, 255)) &&
		Array.isArray(records) &&
		records.length <= MAX_RECORDS &&
		records.every(
			(record) =>
				Array.isArray(record) && record.length <= fields.length && record.every(isCellValue),
		) &&
		optional(raw.drawn, areDrawings) &&
		(raw.sourceXml === undefined || isText(raw.sourceXml, 1_048_576)) &&
		areFilters(raw) &&
		hasLayout(raw)
	);
}

export const pivotSpec: PartSpec<PivotTable> = {
	encode: (pivot) => (pivotShareable(pivot) ? asShared(pivot, sharedPivotForm(pivot)) : undefined),
	decode: (raw) => {
		if (!isRecord(raw) || !isPivot(raw)) return undefined;
		if (JSON.stringify(raw).length > MAX_SHARED_PIVOT_CHARS) return undefined;
		return clone(raw) as unknown as PivotTable;
	},
	natural: nameOf,
	follow: (pivot, encoded, raw) => {
		if (!isRecord(encoded) || !isRecord(raw)) return false;
		const { drawn: _own, ...form } = encoded;
		const { drawn, ...shared } = raw;
		if (!optional(drawn, areDrawings) || !jsonEqual(form, shared)) return false;
		if (drawn) pivot.drawn = structuredClone(drawn) as Drawings;
		else delete pivot.drawn;
		return true;
	},
	stamp: (encoded, known, pivot, { client, from, to, written, filled }) => {
		const { drawn: _own, ...form } = encoded as Record<string, unknown>;
		const { drawn: noted, ...shared } = isRecord(known) ? known : {};
		let drawn = areDrawings(noted) ? (noted as Drawings) : undefined;
		// A refresh that gives the same definition still draws its cells. Formatting does not: writing
		// the definition for that could win over a layout change somebody makes at the same moment.
		const drew = [...(written ?? [])].some((key) => {
			const at = parseAddress(key);
			return !!at && rangeContains(pivot.location, at);
		});
		if (drew || !jsonEqual(form, shared))
			drawn = {
				// Moving a mixed report (a row inserted above it) writes what others typed in it too, so
				// that is not its drawing. A refresh makes a new report, which is not mixed.
				by: pivotOutputMixed(pivot)
					? (drawn?.by ?? [])
					: [...(drawn?.by ?? []), [client, from, to] as DrawnRange].slice(-MAX_DRAWN),
				cells: filled?.(pivot.location) ?? 0,
			};
		if (drawn) pivot.drawn = drawn;
		else delete pivot.drawn;
		return drawn ? { ...form, drawn } : form;
	},
	// The local package's parts stay with the same PivotTable; a remote edit marks it for rewriting.
	adopt: (decoded, local) => {
		if (local?.cacheId !== undefined && keepsCache(local, decoded)) decoded.cacheId = local.cacheId;
		if (local?.partName === undefined) return;
		decoded.partName = local.partName;
		decoded.dirty = true;
	},
};
