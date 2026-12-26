// The formats and conditional formats of a report across an edit and a save. An area is written only
// when everything it names is still in the report, so no index in the file can mean something else.
import type { CellValue, PivotFormatArea, PivotFormatReference, PivotTable } from '../model';
import { attrs } from '../write/xml-out';
import { pivotColumnFields, pivotRowFields, pivotValuesIndex } from './axes';
import { pivotItems, pivotValueKey } from './data';
import { groupLabelsOf } from './groups';
import { pivotMeasures } from './measures';

/** The value fields, where a reference names a field (an unsigned -2). */
export const VALUES_REFERENCE = 4_294_967_294;

/** Whether the look of the report's cells belongs to the report: it keeps formats for its parts. */
export const pivotKeepsLook = (pivot: PivotTable): boolean =>
	!!(pivot.formats?.length || pivot.conditionalFormats?.length);

/** The fields of each axis in order; null stands for the Values field. */
function axesOf(pivot: PivotTable): Record<string, (string | null)[]> {
	const rows: (string | null)[] = pivotRowFields(pivot);
	const columns: (string | null)[] = pivotColumnFields(pivot);
	const at = pivotValuesIndex(pivot);
	if (at >= 0) rows.splice(at, 0, null);
	else if (pivotMeasures(pivot).length > 1) columns.push(null);
	return {
		axisRow: rows,
		axisCol: columns,
		axisPage: pivot.pageFilter ? [pivot.pageFilter.field] : [],
	};
}

/** Where each value field of `old` is in `next`; -1 for one that is gone or could be either of two. */
function movedMeasures(old: PivotTable, next: PivotTable): number[] {
	const measures = pivotMeasures(next);
	return pivotMeasures(old).map((measure) => {
		const same = measures.filter(({ field }) => field === measure.field);
		const exact = same.find(({ caption }) => caption === measure.caption);
		const found = exact ?? (same.length === 1 ? same[0] : undefined);
		return found ? measures.indexOf(found) : -1;
	});
}

/**
 * Fits the areas `next` took over from `old` to its fields. An area goes when its field left the
 * axes, when it is about value fields that are gone, or when it is a stretch of cells counted from
 * a corner (`offset`) of a layout that is no longer there.
 */
export function reconcilePivotAreas(next: PivotTable, old: PivotTable): void {
	if (!pivotKeepsLook(old)) return;
	const axes = axesOf(next);
	const isSame = JSON.stringify([axes, next.layout]) === JSON.stringify([axesOf(old), old.layout]);
	const measures = movedMeasures(old, next);
	const reference = (entry: PivotFormatReference): PivotFormatReference | undefined => {
		if (!entry.measures) return entry;
		const now = entry.measures.map((at) => measures[at] ?? -1).filter((at) => at >= 0);
		return now.length ? { ...entry, measures: now } : undefined;
	};
	const fitted = (area: PivotFormatArea): PivotFormatArea[] => {
		const attributes = { ...area.attributes };
		if (!isSame) {
			if (attributes['offset'] !== undefined) return [];
			if (area.field !== undefined) {
				const { field } = area;
				const axis = Object.keys(axes).find((name) => axes[name]!.includes(field));
				if (!axis) return [];
				if (attributes['axis'] !== undefined) attributes['axis'] = axis;
				if (attributes['fieldPosition'] !== undefined)
					attributes['fieldPosition'] = String(axes[axis]!.indexOf(field));
			} else if (Number(attributes['fieldPosition'] ?? 0)) return [];
		}
		const references = area.references?.map(reference);
		if (references?.some((entry) => !entry)) return [];
		return [
			{
				...area,
				attributes,
				...(references ? { references: references.flatMap((r) => r ?? []) } : {}),
			},
		];
	};
	const formats = old.formats?.flatMap((format) =>
		fitted(format.area).map((area) => ({ ...format, area })),
	);
	if (formats?.length) next.formats = formats;
	else delete next.formats;
	const rules = old.conditionalFormats?.flatMap((rule) => {
		const areas = rule.areas.flatMap(fitted);
		return areas.length ? [{ ...rule, areas }] : [];
	});
	if (rules?.length) next.conditionalFormats = rules;
	else delete next.conditionalFormats;
}

/** Tells the areas that name a field that left the axes, or only items no longer in the source. */
export function pivotAreaIsGone(pivot: PivotTable): (area: PivotFormatArea) => boolean {
	const shown = Object.values(axesOf(pivot)).flat();
	const known = new Map<string, Set<string>>();
	const itemsOf = (field: string) => {
		let keys = known.get(field);
		if (!keys)
			known.set(
				field,
				(keys = new Set(
					(groupLabelsOf(pivot, field) ?? pivotItems(pivot, field)).map((item) =>
						pivotValueKey(item),
					),
				)),
			);
		return keys;
	};
	return (area) =>
		(area.references ?? []).some(
			({ field, items }) =>
				field !== undefined &&
				(!shown.includes(field) ||
					(!!items && !items.some((item) => itemsOf(field).has(pivotValueKey(item))))),
		);
}

export interface PivotIndexes {
	/** The index of a field, -1 when the report does not have it. */
	field(name: string): number;
	/** The position of an item in the field's list, or in the cache's; undefined when it is not there. */
	item(field: number, value: CellValue, viaCache: boolean): number | undefined;
}

function areaXml(area: PivotFormatArea, indexes: PivotIndexes): string {
	const viaCache = ['1', 'true'].includes(area.attributes['cacheIndex'] ?? '');
	const field = typeof area.field === 'string' ? indexes.field(area.field) : -2;
	if (field === -1) return '';
	const references: string[] = [];
	for (const { field: name, items, measures, attributes } of area.references ?? []) {
		const at = name === undefined ? VALUES_REFERENCE : indexes.field(name);
		if (at < 0) return '';
		const xs = measures ?? items?.flatMap((value) => indexes.item(at, value, viaCache) ?? []) ?? [];
		// Without items a reference means all of them, which is not what one that lost them meant.
		if (items && !xs.length) return '';
		references.push(
			`<reference${attrs({ field: at, count: xs.length, ...attributes })}>${xs.map((v) => `<x${attrs({ v: v || undefined })}/>`).join('')}</reference>`,
		);
	}
	return `<pivotArea${attrs({ field: area.field === undefined ? undefined : field, ...area.attributes })}>${references.length ? `<references count="${references.length}">${references.join('')}</references>` : ''}</pivotArea>`;
}

const list = (name: string, entries: string[]): string =>
	entries.length ? `<${name} count="${entries.length}">${entries.join('')}</${name}>` : '';

/** The `formats` and `conditionalFormats` of the definition, without what is not in the report now. */
export function pivotAreasXml(
	pivot: PivotTable,
	indexes: PivotIndexes,
	/** False when the differential formats of the file the report came from are not written. */
	keepsStyles: boolean,
): string {
	const formats = (keepsStyles ? (pivot.formats ?? []) : []).flatMap(({ attributes, area }) => {
		const xml = areaXml(area, indexes);
		return xml ? [`<format${attrs(attributes)}>${xml}</format>`] : [];
	});
	const rules = (pivot.conditionalFormats ?? []).flatMap(({ attributes, priority, areas }) => {
		const xml = areas.map((area) => areaXml(area, indexes)).filter(Boolean);
		return xml.length
			? [
					`<conditionalFormat${attrs({ ...attributes, priority })}>${list('pivotAreas', xml)}</conditionalFormat>`,
				]
			: [];
	});
	return list('formats', formats) + list('conditionalFormats', rules);
}
