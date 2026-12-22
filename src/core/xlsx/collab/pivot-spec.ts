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
import type { PartSpec } from './keyed';
import { isRange, isText } from './part-specs';
import { isRecord, jsonEqual } from './schema';
import { clone, every, isInt, isNum, optional } from './setting-checks';

const MAX_FIELDS = 16_384;
const MAX_RECORDS = 1_048_576;

function isCellValue(value: unknown): value is CellValue {
	if (value === null || typeof value === 'string' || typeof value === 'boolean') return true;
	if (typeof value === 'number') return Number.isFinite(value);
	return isRecord(value) && typeof value.error === 'string' && value.error.length <= 16;
}

const aggregates: readonly string[] = PIVOT_AGGREGATES;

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
	optional(raw.condition, isRecord) &&
	optional(raw.moreConditions, (v) => every(v, MAX_FIELDS, isRecord)) &&
	optional(raw.slicerCacheId, (v) => isInt(v, 2 ** 32 - 1));

type Drawings = NonNullable<PivotTable['drawn']>;
/** Transactions a report remembers: enough for what two people change before they hear of it. */
const MAX_DRAWN = 32;
const isDrawn = (raw: unknown): boolean =>
	Array.isArray(raw) && raw.length === 3 && raw.every((n) => isInt(n, Number.MAX_SAFE_INTEGER));
const areDrawings = (raw: unknown): boolean =>
	isRecord(raw) && isInt(raw.cells, Number.MAX_SAFE_INTEGER) && every(raw.by, MAX_DRAWN, isDrawn);

/** The top-level shape every PivotTable needs; other nested options are checked by the engine's use. */
function isPivot(raw: Record<string, unknown>): boolean {
	const { fields, records } = raw;
	return (
		isText(raw.name, 255) &&
		isText(raw.source, 1024) &&
		isText(raw.rowField, 255) &&
		isText(raw.valueField, 255) &&
		isText(raw.valueCaption, 255) &&
		typeof raw.aggregate === 'string' &&
		aggregates.includes(raw.aggregate) &&
		isRange(raw.location) &&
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
		areFilters(raw)
	);
}

export const pivotSpec: PartSpec<PivotTable> = {
	encode: (pivot) => (pivotShareable(pivot) ? sharedPivotForm(pivot) : undefined),
	decode: (raw) => {
		if (!isRecord(raw) || !isPivot(raw)) return undefined;
		if (JSON.stringify(raw).length > MAX_SHARED_PIVOT_CHARS) return undefined;
		return clone(raw) as unknown as PivotTable;
	},
	natural: (encoded) => {
		const name = isRecord(encoded) ? encoded.name : undefined;
		return typeof name === 'string' ? name : undefined;
	},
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
