// Range.AutoFilter and what a worksheet tells and undoes of its filter.
import { rangeContains, rangeSize, type CellRange } from '../../../xlsx/address';
import type { CustomFilterCondition, DynamicFilterType } from '../../../xlsx/model-filter';
import type { FilterCriteria, Worksheet } from '../../../xlsx/model';
import { colorFilterCriteria } from '../../../xlsx/filter-menu';
import { rgbToUpperHex } from '../../../color/hex-rgb';
import type { ExcelSheetEdit } from '../excel-extras';
import { numeric } from '../excel-format-values';
import { VbaHostError } from '../host-objects';
import type { VbaWorksheetPort } from '../office-excel';
import type { VbaHostClass, VbaHostMember } from '../protocol';
import type { VbaWireObject, VbaWireValue } from '../wire';
import { boolean, choose, code, flag, given, text, TRUE, unsupported } from './arguments';
import { attempt, bounded, open, permit, together } from './edit';
import { method, reading, property, type Members } from './members';
import { sortObject, sortState, type SortContext, type SortState } from './sort';

export const filterConstants = {
	xlAnd: 1,
	xlOr: 2,
	xlTop10Items: 3,
	xlBottom10Items: 4,
	xlTop10Percent: 5,
	xlBottom10Percent: 6,
	xlFilterValues: 7,
	xlFilterCellColor: 8,
	xlFilterFontColor: 9,
	xlFilterIcon: 10,
	xlFilterDynamic: 11,
	...Object.fromEntries(
		'Today Yesterday Tomorrow ThisWeek LastWeek NextWeek ThisMonth LastMonth NextMonth ThisQuarter LastQuarter NextQuarter ThisYear LastYear NextYear YearToDate'
			.split(' ')
			.map((name, i) => ['xlFilter' + name, i + 1]),
	),
	xlFilterAboveAverage: 33,
	xlFilterBelowAverage: 34,
};

export const filterClasses: VbaHostClass[] = [
	{
		name: 'AutoFilter',
		members: [
			...['Range', 'Sort', 'FilterMode', 'Parent', 'Application'].map((name) => reading(name)),
			{ name: 'ApplyFilter', call: true, params: [] },
			{ name: 'ShowAllData', call: true, params: [] },
		],
	},
];
export const filterRangeMembers: VbaHostMember[] = [
	method('AutoFilter', 'Field Criteria1 Operator Criteria2 VisibleDropDown SubField'),
];
export const filterSheetMembers: VbaHostMember[] = [
	property('AutoFilterMode'),
	reading('FilterMode'),
	reading('AutoFilter'),
	reading('Sort'),
	{ name: 'ShowAllData', call: true, params: [] },
];

/** XlDynamicFilterCriteria in its documented order, from 1. */
const dynamic: DynamicFilterType[] = [
	'today',
	'yesterday',
	'tomorrow',
	'thisWeek',
	'lastWeek',
	'nextWeek',
	'thisMonth',
	'lastMonth',
	'nextMonth',
	'thisQuarter',
	'lastQuarter',
	'nextQuarter',
	'thisYear',
	'lastYear',
	'nextYear',
	'yearToDate',
	'Q1',
	'Q2',
	'Q3',
	'Q4',
	'M1',
	'M2',
	'M3',
	'M4',
	'M5',
	'M6',
	'M7',
	'M8',
	'M9',
	'M10',
	'M11',
	'M12',
	'aboveAverage',
	'belowAverage',
];

const MAX_VALUES = 10_000;
const operators = [
	['>=', 'greaterThanOrEqual'],
	['<=', 'lessThanOrEqual'],
	['<>', 'notEqual'],
	['>', 'greaterThan'],
	['<', 'lessThan'],
	['=', 'equal'],
] as const;

function condition(value: VbaWireValue): CustomFilterCondition {
	const written = text(value);
	const found = operators.find(([sign]) => written.startsWith(sign));
	return found
		? { operator: found[1], value: written.slice(found[0].length) }
		: { operator: 'equal', value: written };
}

/** One text without wildcards is an entry of the filter's list, as Excel stores it. */
const listed = ({ operator, value }: CustomFilterCondition): boolean =>
	operator === 'equal' && !/[*?~]/.test(value);

function values(list: readonly string[]): FilterCriteria {
	return {
		values: list.filter((value) => value !== ''),
		...(list.includes('') && { blank: true }),
	};
}

function criteria(
	first: VbaWireValue | undefined,
	operator: number,
	second: VbaWireValue | undefined,
): FilterCriteria | undefined {
	if (operator >= 3 && operator <= 6) {
		const count = given(first) ? numeric(first) : 10;
		if (!(count >= 1 && count <= 500)) throw new VbaHostError(1004);
		return {
			top10: { top: operator % 2 === 1, percent: operator > 4, value: Math.trunc(count) },
		};
	}
	if (operator === 7) {
		if (given(second)) throw unsupported('Range.AutoFilter by groups of dates');
		if (!given(first)) throw new VbaHostError(1004);
		const items = first.t === 'array' ? first.items : [first];
		if (items.length > MAX_VALUES) throw new VbaHostError(1004);
		return values(items.map((item) => condition(item).value));
	}
	if (operator === 8 || operator === 9) {
		if (!given(first)) return colorFilterCriteria(undefined, operator === 8);
		const color = numeric(first);
		if (!(color >= 0 && color <= 0xffffff)) throw new VbaHostError(1004);
		return colorFilterCriteria(
			rgbToUpperHex([color & 255, (color >>> 8) & 255, (color >>> 16) & 255]),
			operator === 8,
		);
	}
	if (operator === 10) throw unsupported('Range.AutoFilter by icon');
	if (operator === 11)
		return {
			dynamic: { type: choose(code(first), new Map(dynamic.map((type, i) => [i + 1, type]))) },
		};
	if (operator !== 1 && operator !== 2) throw new VbaHostError(1004);
	if (!given(first)) {
		if (given(second)) throw new VbaHostError(1004);
		return undefined;
	}
	const conditions = [condition(first), ...(given(second) ? [condition(second)] : [])];
	if (conditions.every(listed) && (conditions.length === 1 || operator === 2))
		return values(conditions.map(({ value }) => value));
	return { custom: { ...(operator === 1 && conditions.length > 1 && { and: true }), conditions } };
}

/** The columns a filter hides rows by. A column may only have lost its button. */
const active = ({ autoFilter }: Worksheet) =>
	(autoFilter?.columns ?? []).filter((column) =>
		Object.keys(column).some((key) => !['offset', 'hiddenButton', 'sourceXml'].includes(key)),
	);

function showAll(edit: ExcelSheetEdit): void {
	// As in Excel, no protection lets a macro change what a filter shows, not even one that lets
	// the user do so.
	permit(edit);
	const { sheet, session, index } = edit;
	const filter = sheet.autoFilter;
	const columns = active(sheet);
	if (!filter || !columns.length) throw new VbaHostError(1004);
	together(edit, () => {
		for (const { offset } of columns)
			session.setFilterCriteria(index, filter.range.start.col + offset, undefined);
	});
}

export function rangeFilter(sheet: VbaWorksheetPort, areas: readonly CellRange[]): Members {
	return {
		AutoFilter: {
			run([field, first, operator, second, button, subField]) {
				const [area] = areas;
				if (!area || areas.length > 1) throw new VbaHostError(1004);
				if (given(subField)) throw unsupported('Range.AutoFilter with SubField');
				const edit = open(sheet);
				permit(edit);
				const { session, index } = edit;
				const table = edit.sheet.tables.find(({ range }) => rangeContains(range, area.start));
				if (!given(field)) {
					if (given(first) || given(second)) throw new VbaHostError(1004);
					if (table) throw unsupported('Range.AutoFilter without a Field in a table');
				}
				const change = given(field) ? criteria(first, code(operator, 1), second) : undefined;
				const filter = edit.sheet.autoFilter;
				if (!given(field) && filter) {
					attempt(() => session.setAutoFilter(index, undefined));
					return TRUE;
				}
				// One cell stands for the list around it; a filter that is there keeps its place.
				const range =
					table?.range ??
					filter?.range ??
					(rangeSize(area) === 1 && sheet.currentRegion ? sheet.currentRegion(area.start) : area);
				bounded(edit, [range]);
				const position = given(field) ? code(field) : 1;
				const col = range.start.col + position - 1;
				if (position < 1 || col > range.end.col) throw new VbaHostError(1004);
				const hidden = given(button) && !flag(button);
				if (hidden && table) throw unsupported('Range.AutoFilter with VisibleDropDown in a table');
				together(edit, () => {
					if (!table && !filter) session.setAutoFilter(index, range);
					if (!given(field)) return;
					session.setFilterCriteria(
						index,
						col,
						change || hidden ? { ...change, ...(hidden && { hiddenButton: true }) } : undefined,
						table?.name,
					);
				});
				return TRUE;
			},
		},
	};
}

export function sheetFilter(context: SortContext) {
	const states = new WeakMap<object, { own: SortState; filter: SortState }>();
	const stateOf = (sheet: VbaWorksheetPort) => {
		const key = sheet.identity ?? sheet;
		let state = states.get(key);
		if (!state) states.set(key, (state = { own: sortState(0), filter: sortState(1) }));
		return state;
	};
	const covered = (sheet: VbaWorksheetPort): CellRange => {
		const range = open(sheet).sheet.autoFilter?.range;
		if (!range) throw new VbaHostError(1004);
		return range;
	};
	const filterObject = (sheet: VbaWorksheetPort, parent: () => VbaWireObject): VbaWireObject => {
		const { objects, application, range } = context;
		const filter: VbaWireObject = objects.add('AutoFilter', {
			get(name) {
				switch (name) {
					case 'Range':
						return range(sheet, [covered(sheet)]);
					case 'Sort':
						return sortObject(
							context,
							sheet,
							stateOf(sheet).filter,
							() => filter,
							() => covered(sheet),
						);
					case 'FilterMode':
						return boolean(active(open(sheet).sheet).length > 0);
					case 'Parent':
						return parent();
					default:
						return application();
				}
			},
			call(name) {
				const edit = open(sheet);
				if (name === 'ShowAllData') showAll(edit);
				else {
					permit(edit, 'autoFilter');
					covered(sheet);
					attempt(() => edit.session.reapplyFilter(edit.index));
				}
				return undefined;
			},
		});
		return filter;
	};
	return (sheet: VbaWorksheetPort, parent: () => VbaWireObject): Members => ({
		AutoFilterMode: {
			get: () => boolean(!!open(sheet).sheet.autoFilter),
			let(value) {
				if (flag(value)) throw new VbaHostError(1004);
				const edit = open(sheet);
				permit(edit, 'autoFilter');
				if (edit.sheet.autoFilter) attempt(() => edit.session.setAutoFilter(edit.index, undefined));
			},
		},
		FilterMode: { get: () => boolean(active(open(sheet).sheet).length > 0) },
		AutoFilter: {
			get: () =>
				open(sheet).sheet.autoFilter ? filterObject(sheet, parent) : { t: 'object', id: null },
		},
		Sort: { get: () => sortObject(context, sheet, stateOf(sheet).own, parent) },
		ShowAllData: {
			run() {
				showAll(open(sheet));
				return undefined;
			},
		},
	});
}
