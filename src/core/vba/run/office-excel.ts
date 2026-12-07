import { formatRange, MAX_COL, MAX_ROW, parseRange, type CellRange } from '../../xlsx/address';
import { cellError, type CellValue, type ErrorCode } from '../../xlsx/model';
import { VbaHostError } from './host-objects';
import {
	officeCollection,
	officeCollectionClass,
	officeGetters,
	officeIndex,
	officeIndexedProperty,
	officeItem,
	officeLong,
	officeText,
	type VbaOfficeHost,
} from './office';
import type { VbaWireValue } from './wire';

export interface VbaWorksheetPort {
	readonly name: string;
	readonly codeName?: string;
	read(row: number, col: number): CellValue;
	write(range: CellRange, values: CellValue[][]): void;
}

const MAX_CELLS = 4096;
const MAX_TEXT = 32767;

const EXCEL_ERRORS = new Map<ErrorCode, number>([
	['#NULL!', 2000],
	['#DIV/0!', 2007],
	['#VALUE!', 2015],
	['#REF!', 2023],
	['#NAME?', 2029],
	['#NUM!', 2036],
	['#N/A', 2042],
	['#SPILL!', 2045],
	['#CALC!', 2050],
]);
const VBA_ERRORS = new Map(Array.from(EXCEL_ERRORS, ([code, number]) => [number, cellError(code)]));

function excelValue(value: CellValue): VbaWireValue {
	if (typeof value === 'string') {
		if (value.length > MAX_TEXT) throw new VbaHostError(7);
		return officeText(value);
	}
	if (typeof value === 'number') return { t: 'double', v: value };
	if (typeof value === 'boolean') return { t: 'boolean', v: value };
	if (value === null) return { t: 'empty' };
	return { t: 'error', v: EXCEL_ERRORS.get(value.error) ?? 2015 };
}

function excelInput(value: VbaWireValue): CellValue {
	switch (value.t) {
		case 'empty':
			return null;
		case 'string':
			if (value.v.length > MAX_TEXT) throw new VbaHostError(1004);
			return value.v;
		case 'boolean':
		case 'byte':
		case 'integer':
		case 'long':
		case 'single':
		case 'double':
		case 'date':
			return value.v;
		case 'error': {
			const cell = VBA_ERRORS.get(value.v);
			if (cell) return cell;
			throw new VbaHostError(13);
		}
		default:
			throw new VbaHostError(13);
	}
}

function rangeValues(value: VbaWireValue, rows: number, cols: number): CellValue[][] {
	if (value.t !== 'array') {
		const cell = excelInput(value);
		if (typeof cell === 'string' && cell.length * rows * cols > 1_000_000)
			throw new VbaHostError(7);
		return Array.from({ length: rows }, () => Array<CellValue>(cols).fill(cell));
	}
	const [rowBounds, colBounds] = value.bounds;
	if (value.bounds.length !== 2 || !rowBounds || !colBounds)
		throw new VbaHostError(1004, 'Assign a two-dimensional array to the range.');
	const height = rowBounds[1] - rowBounds[0] + 1;
	const width = colBounds[1] - colBounds[0] + 1;
	let chars = 0;
	return Array.from({ length: rows }, (_, row) =>
		Array.from({ length: cols }, (_, col) => {
			const item = row < height && col < width ? value.items[col * height + row] : undefined;
			const cell = item ? excelInput(item) : cellError('#N/A');
			if (typeof cell === 'string') chars += cell.length;
			if (chars > 1_000_000) throw new VbaHostError(7);
			return cell;
		}),
	);
}

/** The open workbook, its visible sheet and bounded A1 cell values. */
export function excelVbaHost(input: {
	readonly name: () => string;
	readonly sheets: () => readonly VbaWorksheetPort[];
	readonly activeSheet: () => number;
	readonly readOnly: () => boolean;
}): VbaOfficeHost {
	return (objects) => {
		const sheetMembers = [
			{ name: 'Range', get: true, params: ['Cell1'], required: 1 },
			{ name: 'Cells', get: true, params: ['RowIndex', 'ColumnIndex'], required: 2 },
		] as const;
		objects.defineClass({
			name: 'Application',
			members: [
				{ name: 'Name', get: true },
				{ name: 'ActiveWorkbook', get: true },
				{ name: 'ActiveSheet', get: true },
				officeIndexedProperty('Worksheets'),
				...sheetMembers,
			],
		});
		objects.defineClass({
			name: 'Workbook',
			members: [
				{ name: 'Name', get: true },
				{ name: 'ActiveSheet', get: true },
				officeIndexedProperty('Worksheets'),
			],
		});
		officeCollectionClass(objects, 'Worksheets');
		objects.defineClass({
			name: 'Worksheet',
			members: [{ name: 'Name', get: true }, ...sheetMembers],
		});
		objects.defineClass({
			name: 'Range',
			defaultMember: 'Value',
			members: [
				{ name: 'Value', get: true, let: true },
				{ name: 'Value2', get: true, let: true },
				{ name: 'Address', get: true },
				{ name: 'Count', get: true },
			],
		});
		const range = (sheet: VbaWorksheetPort, area: CellRange) => {
			const rows = area.end.row - area.start.row + 1;
			const cols = area.end.col - area.start.col + 1;
			if (rows * cols > MAX_CELLS || area.end.row > MAX_ROW || area.end.col > MAX_COL)
				throw new VbaHostError(1004);
			const read = (): VbaWireValue => {
				if (rows * cols === 1) return excelValue(sheet.read(area.start.row, area.start.col));
				const items: VbaWireValue[] = [];
				let chars = 0;
				for (let col = area.start.col; col <= area.end.col; col++) {
					for (let row = area.start.row; row <= area.end.row; row++) {
						const value = excelValue(sheet.read(row, col));
						if (value.t === 'string') chars += value.v.length;
						if (chars > 1_000_000) throw new VbaHostError(7);
						items.push(value);
					}
				}
				return {
					t: 'array',
					bounds: [
						[1, rows],
						[1, cols],
					],
					items,
				};
			};
			return objects.add('Range', {
				get: officeGetters({
					Value: read,
					Value2: read,
					Address: () => officeText(formatRange(area).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')),
					Count: () => officeLong(rows * cols),
				}),
				let: (_member, _args, value) => {
					if (input.readOnly()) throw new VbaHostError(1004, 'The workbook is read-only.');
					sheet.write(area, rangeValues(value, rows, cols));
				},
			});
		};
		const sheetRanges = (sheet: () => VbaWorksheetPort) => ({
			Range: ([address]: readonly VbaWireValue[]) => {
				const area = address?.t === 'string' && address.v.length <= 32 && parseRange(address.v);
				if (!area) throw new VbaHostError(1004);
				return range(sheet(), area);
			},
			Cells: ([row, col]: readonly VbaWireValue[]) => {
				const cell = { row: officeIndex(row) - 1, col: officeIndex(col) - 1 };
				if (cell.row < 0 || cell.col < 0 || cell.row > MAX_ROW || cell.col > MAX_COL)
					throw new VbaHostError(1004);
				return range(sheet(), { start: cell, end: cell });
			},
		});
		const worksheet = (sheet: VbaWorksheetPort) =>
			objects.add('Worksheet', {
				get: officeGetters({ Name: () => officeText(sheet.name), ...sheetRanges(() => sheet) }),
			});
		const currentSheet = () => {
			const sheet = input.sheets()[input.activeSheet()];
			if (!sheet) throw new VbaHostError(91);
			return sheet;
		};
		const worksheets = officeCollection(objects, 'Worksheets', input.sheets, worksheet);
		const indexedWorksheets = ([index]: readonly VbaWireValue[]) =>
			index && index.t !== 'missing' ? officeItem(input.sheets(), index, worksheet) : worksheets;
		const workbook = objects.add('Workbook', {
			get: officeGetters({
				Name: () => officeText(input.name()),
				ActiveSheet: () => worksheet(currentSheet()),
				Worksheets: indexedWorksheets,
			}),
		});
		const application = objects.add('Application', {
			get: officeGetters({
				Name: () => officeText('Microsoft Excel'),
				ActiveWorkbook: () => workbook,
				ActiveSheet: () => worksheet(currentSheet()),
				Worksheets: indexedWorksheets,
				...sheetRanges(currentSheet),
			}),
		});
		return {
			globals: [
				{ name: 'Application', object: application },
				{ name: 'ActiveWorkbook', object: workbook },
			],
			globalObject: application,
			documentObject: (name, cls) => {
				if (cls === 'Workbook') return workbook;
				if (cls !== 'Worksheet') return undefined;
				const sheet = input
					.sheets()
					.find((sheet) => sheet.codeName?.toLowerCase() === name.toLowerCase());
				return sheet && worksheet(sheet);
			},
		};
	};
}
