import type { CellRange } from '../../xlsx/address';
import { calcData, calcInput, calcNumber, calcString } from './calc-data';
import { namedArea } from './excel-names';
import { ExcelArea, RangeReferences, worksheetArea } from './excel-range';
import { excelInput } from './excel-values';
import { VbaHostError } from './host-objects';
import {
	officeGetters,
	officeIndex,
	officeNumeric,
	officeText,
	type VbaOfficeHost,
} from './office';
import { excelVbaHost, type VbaWorksheetPort } from './office-excel';
import type { VbaWireObject, VbaWireValue } from './wire';

import {
	unoRead as read,
	unoProperty as property,
	unoString as text,
	unoIndexMembers,
	unoIndexAccess,
	unoServiceMembers,
	unoServices,
	unoNameMembers,
	unoNames,
} from './uno-members';
const cellAccess = [
	read('getCellByPosition', 'Column', 'Row'),
	read('getCellRangeByPosition', 'Left', 'Top', 'Right', 'Bottom'),
];
const fields = ['Value', 'String', 'DataArray'];
/** Calc's VBA-compatible spreadsheet subset, scoped to the supplied workbook.
 * No service manager, desktop, external documents or add-in caller is exposed. */
export function calcVbaHost(input: Parameters<typeof excelVbaHost>[0]): VbaOfficeHost {
	return (objects) => {
		if (input.isAddin?.()) throw new VbaHostError(91);
		const office = excelVbaHost(input)(objects);
		const refs = new RangeReferences(objects, (sheet, name) => namedArea(input, sheet, name));
		objects.defineClass({
			name: 'CalcDocument',
			members: [
				...unoServiceMembers,
				read('Sheets'),
				read('getSheets'),
				read('CurrentController'),
				read('getCurrentController'),
			],
		});
		objects.defineClass({
			name: 'CalcController',
			members: [read('ActiveSheet'), read('getActiveSheet')],
		});
		objects.defineClass({
			name: 'CalcSheets',
			members: [
				...unoIndexMembers,
				...unoNameMembers,
				read('getByName', 'Name'),
				read('hasByName', 'Name'),
			],
		});
		objects.defineClass({
			name: 'CalcSheet',
			members: [
				read('Name'),
				read('getName'),
				read('getCellRangeByName', 'RangeName'),
				...cellAccess,
			],
		});
		objects.defineClass({ name: 'CalcRange', members: [...cellAccess, ...property('DataArray')] });
		objects.defineClass({
			name: 'CalcCell',
			members: [...cellAccess, ...fields.flatMap(property)],
		});

		const access = (sheet: VbaWorksheetPort, area: CellRange) => {
			const position = (column?: VbaWireValue, row?: VbaWireValue) => {
				const col = area.start.col + officeIndex(column);
				const r = area.start.row + officeIndex(row);
				if (col < area.start.col || col > area.end.col || r < area.start.row || r > area.end.row)
					throw new VbaHostError(9);
				return { row: r, col };
			};
			return {
				getCellByPosition: ([col, row]: readonly VbaWireValue[]) => {
					const cell = position(col, row);
					return range(sheet, { start: cell, end: cell });
				},
				getCellRangeByPosition: ([left, top, right, bottom]: readonly VbaWireValue[]) =>
					range(sheet, { start: position(left, top), end: position(right, bottom) }),
			};
		};
		function range(sheet: VbaWorksheetPort, area: CellRange): VbaWireObject {
			const bounds = new ExcelArea(area);
			const { row, col } = area.start;
			const write = (member: string, value?: VbaWireValue) => {
				if (input.readOnly() || input.isAddin?.()) throw new VbaHostError(1004);
				if (!value) throw new VbaHostError(449);
				if (member === 'DataArray') return sheet.write(area, calcInput(value, area));
				if (member === 'Value') return sheet.write(area, [[officeNumeric(value)]]);
				if (member !== 'String') throw new VbaHostError(438);
				const string = text(value);
				sheet.write(area, [[string === '' ? null : excelInput(value)]]);
			};
			const value = () => calcNumber(sheet.read(row, col));
			const string = () => officeText(sheet.text?.(row, col) ?? calcString(sheet.read(row, col)));
			const data = () => calcData(sheet, area);
			return objects.add(bounds.count === 1 ? 'CalcCell' : 'CalcRange', {
				get: officeGetters({
					...access(sheet, area),
					Value: value,
					getValue: value,
					String: string,
					getString: string,
					DataArray: data,
					getDataArray: data,
				}),
				let: (member, _args, next) => write(member, next),
				call: (member, [next]) => {
					write(member.slice(3), next);
					return undefined;
				},
			});
		}
		const wrap = (sheet?: VbaWorksheetPort) => {
			if (!sheet) throw new VbaHostError(9);
			const name = () => officeText(sheet.name);
			return objects.add('CalcSheet', {
				get: officeGetters({
					...access(sheet, worksheetArea('cell', undefined)),
					Name: name,
					getName: name,
					getCellRangeByName: ([arg]) => {
						if (text(arg).length > 255) throw new VbaHostError(1004);
						return range(sheet, refs.resolve(sheet, arg, undefined));
					},
				}),
			});
		};

		const byName = (arg?: VbaWireValue) => {
			const name = text(arg).toLowerCase();
			return input.sheets().find((sheet) => sheet.name.toLowerCase() === name);
		};
		const sheets = objects.add('CalcSheets', {
			get: officeGetters({
				...unoIndexAccess(input.sheets, wrap),
				...unoNames(input.sheets),
				getByName: ([name]) => wrap(byName(name)),
				hasByName: ([name]) => ({ t: 'boolean', v: !!byName(name) }),
			}),
		});
		const active = () => wrap(input.sheets()[input.activeSheet()]);
		const controller = objects.add('CalcController', {
			get: officeGetters({
				ActiveSheet: active,
				getActiveSheet: active,
			}),
		});
		const document = objects.add('CalcDocument', {
			get: officeGetters({
				...unoServices('com.sun.star.sheet.SpreadsheetDocument'),
				Sheets: () => sheets,
				getSheets: () => sheets,
				CurrentController: () => controller,
				getCurrentController: () => controller,
			}),
		});
		return { ...office, globals: [...office.globals, { name: 'ThisComponent', object: document }] };
	};
}
