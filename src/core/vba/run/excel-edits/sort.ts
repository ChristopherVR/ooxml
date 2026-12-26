// Range.Sort and the Sort object of a worksheet or its filter, as the recorder writes them.
import { rangeContains, rangeSize, type CellRange } from '../../../xlsx/address';
import type { SortKey } from '../../../xlsx/edit/sort-keys';
import { guessHeader } from '../../../xlsx/guess-header';
import type { ExcelSheetEdit } from '../excel-extras';
import type { RangeReferences } from '../excel-range';
import { VbaHostError, type VbaHostHandler, type VbaHostObjects } from '../host-objects';
import { officeIndex, officeLong } from '../office';
import type { VbaWorksheetPort } from '../office-excel';
import type { VbaHostClass, VbaHostMember } from '../protocol';
import type { VbaWireObject, VbaWireValue } from '../wire';
import { boolean, code, flag, given, TRUE, unsupported } from './arguments';
import {
	attempt,
	bounded,
	fromEdge,
	open,
	permit,
	permitCells,
	wholeColumns,
	wholeRows,
} from './edit';
import { method, properties, reading, type Members } from './members';

export const sortConstants = {
	xlAscending: 1,
	xlDescending: 2,
	xlGuess: 0,
	xlYes: 1,
	xlNo: 2,
	xlTopToBottom: 1,
	xlLeftToRight: 2,
	xlSortColumns: 1,
	xlSortRows: 2,
	xlPinYin: 1,
	xlStroke: 2,
	xlSortNormal: 0,
	xlSortTextAsNumbers: 1,
	xlSortOnValues: 0,
	xlSortOnCellColor: 1,
	xlSortOnFontColor: 2,
	xlSortOnIcon: 3,
};
const MAX_FIELDS = 64;

const common = [reading('Parent'), reading('Application')];
const addField = 'Key SortOn Order CustomOrder DataOption';
export const sortClasses: VbaHostClass[] = [
	{
		name: 'Sort',
		members: [
			...properties('Header MatchCase Orientation SortMethod'),
			reading('Rng'),
			reading('SortFields'),
			{ name: 'SetRange', call: true, params: ['Rng'], required: 1 },
			{ name: 'Apply', call: true, params: [] },
			...common,
		],
	},
	{
		name: 'SortFields',
		defaultMember: 'Item',
		members: [
			reading('Count'),
			{ name: 'Item', get: true, params: ['Index'], required: 1 },
			{ name: 'Clear', call: true, params: [] },
			method('Add', addField, 1),
			method('Add2', `${addField} SubField`, 1),
			...common,
		],
	},
	{
		name: 'SortField',
		members: [
			...['Key', 'SortOn', 'Priority', 'DataOption'].map((name) => reading(name)),
			...properties('Order'),
			{ name: 'Delete', call: true, params: [] },
			...common,
		],
	},
];
export const sortMembers: VbaHostMember[] = [
	method(
		'Sort',
		'Key1 Order1 Key2 Type Order2 Key3 Order3 Header OrderCustom MatchCase Orientation SortMethod DataOption1 DataOption2 DataOption3',
	),
];

interface Field {
	readonly key: CellRange;
	descending: boolean;
	readonly list?: readonly string[];
}
export interface SortState {
	fields: Field[];
	area?: CellRange;
	header: number;
	matchCase: boolean;
	orientation: number;
	method: number;
}
export const sortState = (header: number): SortState => ({
	fields: [],
	header,
	matchCase: false,
	orientation: 1,
	method: 1,
});

function between(value: number, low: number, high: number): number {
	if (value < low || value > high) throw new VbaHostError(1004);
	return value;
}

/** Whole rows or columns that begin blank have no labels, whatever Header says, as in Excel. */
function blankStart({ sheet }: ExcelSheetEdit, asked: CellRange, across: boolean): boolean {
	const { start, end } = asked;
	if (across ? !wholeRows(asked) : !wholeColumns(asked)) return false;
	const filled = (row: number, col: number) => {
		const cell = sheet.rows.get(row)?.get(col);
		return cell?.formula !== undefined || (cell?.value ?? null) !== null;
	};
	if (across) {
		for (let row = start.row; row <= end.row; row++) if (filled(row, start.col)) return false;
	} else for (let col = start.col; col <= end.col; col++) if (filled(start.row, col)) return false;
	return true;
}

function sortCells(sheet: VbaWorksheetPort, asked: CellRange, state: SortState): void {
	const { fields, header, matchCase, orientation } = state;
	const edit = open(sheet);
	permit(edit, 'sort');
	if (!fields.length) throw new VbaHostError(1004);
	bounded(edit, [asked]);
	const area = fromEdge(edit, asked);
	if (!area) return;
	const across = orientation === 2;
	const keys = fields.map(({ key, descending, list }): SortKey => {
		if (!rangeContains(area, key.start)) throw new VbaHostError(1004);
		return {
			col: across ? key.start.row : key.start.col,
			descending,
			...(list && { customList: list }),
		};
	});
	permitCells(edit, [area]);
	const labels =
		(header === 1 || (header === 0 && !across && guessHeader(edit.sheet, area))) &&
		!blankStart(edit, asked, across);
	attempt(() =>
		edit.session.sort(edit.index, area, keys, labels, {
			leftToRight: across,
			caseSensitive: matchCase,
		}),
	);
}

export function rangeSort(
	refs: RangeReferences,
	sheet: VbaWorksheetPort,
	areas: readonly CellRange[],
): Members {
	return {
		Sort: {
			run(args) {
				const [key1, order1, key2, type, order2, key3, order3, header] = args;
				const [custom, matchCase, orientation, sortMethod, ...options] = args.slice(8);
				if (given(type)) throw unsupported('Range.Sort of a PivotTable');
				if (code(custom, 1) !== 1) throw unsupported('Range.Sort with OrderCustom');
				if (options.some((option) => code(option, 0) !== 0))
					throw unsupported('Range.Sort with xlSortTextAsNumbers');
				between(code(sortMethod, 1), 1, 2);
				const [area] = areas;
				if (!area || areas.length > 1) throw new VbaHostError(1004);
				const state = sortState(between(code(header, 2), 0, 2));
				for (const [key, order] of [
					[key1, order1],
					[key2, order2],
					[key3, order3],
				])
					if (given(key))
						state.fields.push({
							key: refs.resolve(sheet, key, undefined),
							descending: between(code(order, 1), 1, 2) === 2,
						});
				state.matchCase = flag(matchCase);
				state.orientation = between(code(orientation, 1), 1, 2);
				// One cell stands for the list around it.
				sortCells(
					sheet,
					rangeSize(area) === 1 && sheet.currentRegion ? sheet.currentRegion(area.start) : area,
					state,
				);
				return TRUE;
			},
		},
	};
}

export interface SortContext {
	readonly objects: VbaHostObjects;
	readonly refs: RangeReferences;
	application(): VbaWireObject;
	range(sheet: VbaWorksheetPort, areas: readonly CellRange[]): VbaWireObject;
}

/** The Sort object over `state`; the one of a filter sorts what the filter covers. */
export function sortObject(
	{ objects, refs, application, range }: SortContext,
	sheet: VbaWorksheetPort,
	state: SortState,
	parent: () => VbaWireObject,
	filtered?: () => CellRange,
): VbaWireObject {
	const area = () => filtered?.() ?? state.area;
	const field = (item: Field, owner: () => VbaWireObject): VbaWireObject => {
		const position = () => {
			const at = state.fields.indexOf(item);
			if (at < 0) throw new VbaHostError(1004);
			return at;
		};
		return objects.add('SortField', {
			get(name) {
				const at = position();
				if (name === 'Key') return range(sheet, [item.key]);
				if (name === 'Order') return officeLong(item.descending ? 2 : 1);
				if (name === 'Priority') return officeLong(at + 1);
				if (name === 'Parent') return owner();
				return name === 'Application' ? application() : officeLong(0);
			},
			let(_name, _args, value) {
				position();
				item.descending = between(code(value), 1, 2) === 2;
			},
			call() {
				state.fields.splice(position(), 1);
				return undefined;
			},
		});
	};
	const add = ([key, on, order, custom, option]: readonly VbaWireValue[]): VbaWireObject => {
		if (state.fields.length >= MAX_FIELDS) throw new VbaHostError(1004);
		if (code(on, 0) !== 0) throw unsupported('SortFields.Add by color or icon');
		if (code(option, 0) !== 0) throw unsupported('SortFields.Add with xlSortTextAsNumbers');
		let list: string[] | undefined;
		if (given(custom)) {
			if (custom.t !== 'string') throw unsupported('SortFields.Add with a numbered custom list');
			list = custom.v
				.split(',')
				.map((item) => item.trim())
				.filter(Boolean);
		}
		const item: Field = {
			key: refs.resolve(sheet, key, undefined),
			descending: between(code(order, 1), 1, 2) === 2,
			...(list?.length && { list }),
		};
		state.fields.push(item);
		return field(item, fields);
	};
	const fields = (): VbaWireObject => {
		const handler: VbaHostHandler = {
			get(name, args) {
				if (name === 'Count') return officeLong(state.fields.length);
				if (name === 'Parent') return sort;
				if (name === 'Application') return application();
				if (name !== 'Item') return add(args);
				const item = state.fields[officeIndex(args[0]) - 1];
				if (!item) throw new VbaHostError(1004);
				return field(item, fields);
			},
			call(name, args) {
				if (name !== 'Clear') return add(args);
				state.fields = [];
				return undefined;
			},
		};
		return objects.add('SortFields', handler);
	};
	const sort: VbaWireObject = objects.add('Sort', {
		get(name) {
			switch (name) {
				case 'Header':
					return officeLong(state.header);
				case 'MatchCase':
					return boolean(state.matchCase);
				case 'Orientation':
					return officeLong(state.orientation);
				case 'SortMethod':
					return officeLong(state.method);
				case 'SortFields':
					return fields();
				case 'Parent':
					return parent();
				case 'Application':
					return application();
				default: {
					const set = area();
					if (!set) throw new VbaHostError(1004);
					return range(sheet, [set]);
				}
			}
		},
		let(name, _args, value) {
			if (name === 'MatchCase') state.matchCase = flag(value);
			else if (name === 'Header') state.header = between(code(value), 0, 2);
			else if (name === 'Orientation') state.orientation = between(code(value), 1, 2);
			else state.method = between(code(value), 1, 2);
		},
		call(name, args) {
			if (name === 'SetRange') {
				if (filtered) throw new VbaHostError(1004);
				state.area = refs.resolve(sheet, args[0], undefined);
				return undefined;
			}
			const set = area();
			if (!set) throw new VbaHostError(1004);
			sortCells(sheet, set, state);
			return undefined;
		},
	});
	return sort;
}
