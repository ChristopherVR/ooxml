import { elements, first, NS, type XmlElement } from '../../xml/index';
import { isX14IconSet } from '../conditional-icons';
import { RICH_TYPES_NS } from '../rich-namespaces';
import type {
	AutoFilterColumn,
	DateGroupItem,
	DateGroupLevel,
	DifferentialStyle,
	DynamicFilterType,
	FilterOperator,
} from '../model';
import {
	att,
	xAtt,
	boolAttr,
	numAttr,
	outerXml,
	selfContainedXml,
	xChildren,
	xFirst,
} from './xml-util';

/** The default SpreadsheetML declaration xmldom adds to a serialized fragment's first tag. */
const MAIN_NS_DECL =
	/(?<=^<[^>]*) xmlns="http:\/\/schemas\.openxmlformats\.org\/spreadsheetml\/2006\/main"/;

const OPERATORS = new Set<string>([
	'equal',
	'lessThan',
	'lessThanOrEqual',
	'notEqual',
	'greaterThanOrEqual',
	'greaterThan',
]);
const LEVELS = new Set<string>(['year', 'month', 'day', 'hour', 'minute', 'second']);

function readDateGroup(node: XmlElement): DateGroupItem | undefined {
	const grouping = att(node, 'dateTimeGrouping');
	const year = numAttr(node, 'year');
	if (year === undefined || !grouping || !LEVELS.has(grouping)) return undefined;
	const item: DateGroupItem = { year, grouping: grouping as DateGroupLevel };
	for (const key of ['month', 'day', 'hour', 'minute', 'second'] as const) {
		const value = numAttr(node, key);
		if (value !== undefined) item[key] = value;
	}
	return item;
}

/**
 * Excel 16 also stores calendar picks in xlrd2. Only interpret a list made
 * entirely of calendar groups. The saved column XML retains the extension.
 */
function extendedDateGroups(column: XmlElement): DateGroupItem[] | undefined {
	const list = xFirst(column, 'extLst');
	if (!list || elements(column).length !== 1) return undefined;
	const ext = xChildren(list, 'ext').find(
		(node) => att(node, 'uri')?.toUpperCase() === '{1AD28BCE-077C-4C59-8B6E-1921CE8616D4}',
	);
	const rich = first(ext, 'filterColumn', RICH_TYPES_NS);
	const filters = first(rich, 'filters', RICH_TYPES_NS);
	if (
		!ext ||
		!rich ||
		!filters ||
		elements(ext).length !== 1 ||
		elements(rich).length !== 1 ||
		boolAttr(filters, 'blank')
	)
		return undefined;
	const groups: DateGroupItem[] = [];
	for (const child of elements(filters)) {
		if (
			child.namespaceURI !== RICH_TYPES_NS ||
			child.localName !== 'dateGroupItem' ||
			elements(child).length
		)
			return undefined;
		const group = readDateGroup(child);
		if (!group || !['year', 'month', 'day'].includes(group.grouping)) return undefined;
		if (group.grouping !== 'year' && group.month === undefined) return undefined;
		if (group.grouping === 'day' && group.day === undefined) return undefined;
		groups.push(group);
	}
	return groups.length ? groups : undefined;
}

/** The one `x14` element in the choice of an `mc:AlternateContent`, when it has that name. */
export function x14Choice(alternate: XmlElement | undefined, name: string): XmlElement | undefined {
	if (alternate?.namespaceURI !== NS.mc || alternate.localName !== 'AlternateContent')
		return undefined;
	const choice = first(alternate, 'Choice', NS.mc);
	const [node, extra] = choice ? elements(choice) : [];
	return !extra && node?.namespaceURI === NS.x14 && node.localName === name ? node : undefined;
}

/**
 * An icon filter of an Excel 2010 set: `x14:iconFilter` in the choice of an `mc:AlternateContent`
 * (MS-XLSX 2.2.4.12). Undefined for anything else in there, which stays as read.
 */
export function x14IconFilter(alternate: XmlElement | undefined): XmlElement | undefined {
	const icon = x14Choice(alternate, 'iconFilter');
	const set = att(icon, 'iconSet');
	const id = numAttr(icon, 'iconId');
	return set && isX14IconSet(set) && Number.isInteger(id) && id! >= 0 && id! < Number(set[0])
		? icon
		: undefined;
}

/** Reads a `<filterColumn>`; `dxfs` resolves a colour filter's differential format. */
export function readFilterColumn(
	column: XmlElement,
	dxfs?: readonly DifferentialStyle[],
): AutoFilterColumn {
	const entry: AutoFilterColumn = { offset: numAttr(column, 'colId') ?? 0 };
	const filters = xFirst(column, 'filters');
	if (filters) {
		entry.values = xChildren(filters, 'filter').map((f) => xAtt(f, 'val') ?? '');
		if (boolAttr(filters, 'blank')) entry.blank = true;
		const groups = xChildren(filters, 'dateGroupItem')
			.map(readDateGroup)
			.filter((g): g is DateGroupItem => g !== undefined);
		if (groups.length) entry.dateGroups = groups;
	} else {
		const groups = extendedDateGroups(column);
		if (groups) entry.dateGroups = groups;
	}
	const custom = xFirst(column, 'customFilters');
	if (custom) {
		const conditions = xChildren(custom, 'customFilter').map((c) => {
			const op = att(c, 'operator') ?? 'equal';
			return {
				operator: (OPERATORS.has(op) ? op : 'equal') as FilterOperator,
				value: xAtt(c, 'val') ?? '',
			};
		});
		entry.custom = { ...(boolAttr(custom, 'and') ? { and: true as const } : {}), conditions };
	}
	const top = xFirst(column, 'top10');
	if (top) {
		const filterValue = numAttr(top, 'filterVal');
		entry.top10 = {
			top: boolAttr(top, 'top', true),
			percent: boolAttr(top, 'percent', false),
			value: numAttr(top, 'val') ?? 10,
			...(filterValue !== undefined ? { filterValue } : {}),
		};
	}
	const dynamic = xFirst(column, 'dynamicFilter');
	if (dynamic) {
		const value = numAttr(dynamic, 'val');
		const maxValue = numAttr(dynamic, 'maxVal');
		entry.dynamic = {
			type: (att(dynamic, 'type') ?? 'null') as DynamicFilterType,
			...(value !== undefined ? { value } : {}),
			...(maxValue !== undefined ? { maxValue } : {}),
		};
	}
	const color = xFirst(column, 'colorFilter');
	if (color) {
		const dxfId = numAttr(color, 'dxfId');
		const style = dxfId === undefined ? undefined : dxfs?.[dxfId];
		entry.color = {
			cellColor: boolAttr(color, 'cellColor', true),
			...(dxfId !== undefined ? { dxfId } : {}),
			...(style ? { style: structuredClone(style) } : {}),
		};
	}
	const alternate = first(column, 'AlternateContent', NS.mc);
	const icon = xFirst(column, 'iconFilter') ?? x14IconFilter(alternate);
	const iconSet = att(icon, 'iconSet');
	if (iconSet) {
		const iconId = numAttr(icon, 'iconId');
		entry.icon = { iconSet, ...(iconId !== undefined ? { iconId } : {}) };
	}
	if (boolAttr(column, 'hiddenButton')) entry.hiddenButton = true;
	// A kept `Requires` needs its prefix declared inside the fragment.
	const xml = alternate ? selfContainedXml(column) : outerXml(column);
	entry.sourceXml = xml.replace(MAIN_NS_DECL, '');
	return entry;
}
