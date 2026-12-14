import { VbaHostError, type VbaHostObjects } from './host-objects';
import { officeGetters, officeIndex, officeLong, officeText } from './office';
import {
	unoIndexAccess,
	unoIndexMembers,
	unoNameMembers,
	unoNames,
	unoRead,
	unoServices,
	unoServiceMembers,
	unoString,
} from './uno-members';
import type { VbaWireObject, VbaWireValue } from './wire';
import type { Span, WordStory, WordStoryPort } from './word-story';
import { storyTables } from './word-table-model';

export const writerTableMembers = [unoRead('TextTables'), unoRead('getTextTables')];

export function writerTables(
	objects: VbaHostObjects,
	input: WordStoryPort,
	story: WordStory,
	makeCell: (read: () => Span) => VbaWireObject,
) {
	const model = storyTables(input, story);
	objects.defineClass({
		name: 'WriterTables',
		members: [
			...unoIndexMembers,
			...unoNameMembers,
			unoRead('getByName', 'aName'),
			unoRead('hasByName', 'aName'),
		],
	});
	objects.defineClass({
		name: 'WriterTable',
		members: [
			...unoServiceMembers,
			...['Rows', 'Columns', 'Name', 'CellNames'].flatMap((name) => [
				unoRead(name),
				unoRead('get' + name),
			]),
			unoRead('getCellByName', 'aCellName'),
			unoRead('getCellByPosition', 'nColumn', 'nRow'),
		],
	});
	objects.defineClass({
		name: 'WriterTableAxis',
		members: [unoRead('Count'), unoRead('getCount'), unoRead('hasElements')],
	});

	const table = (entry: ReturnType<typeof model.list>[number]) => {
		const t = model.open(entry);
		const axis = (isRow: boolean) => () => {
			const count = () => officeLong(isRow ? t.grid().rows.length : t.grid().width);
			return objects.add('WriterTableAxis', {
				get: officeGetters({
					Count: count,
					getCount: count,
					hasElements: () => ({ t: 'boolean', v: true }),
				}),
			});
		};
		const rows = axis(true),
			columns = axis(false);
		const name = () => officeText(t.name);
		const cell = (row: number, col: number) => {
			const read = () => {
				const span = t.cell(row, col, 9);
				return { start: span.start, end: span.end - 2 };
			};
			read();
			return makeCell(read);
		};
		const names = () => {
			const { width, rows } = t.grid();
			// Writer does not use Calc's A1 alphabet for wider tables.
			// Keep numeric position access available on all grids.
			if (width > 26) throw new VbaHostError(445);
			if (width * rows.length > 4096) throw new VbaHostError(7);
			return unoNames(() =>
				rows.flatMap((row, r) =>
					row.map((_, c) => ({ name: String.fromCharCode(65 + c) + (r + 1) })),
				),
			).getElementNames();
		};
		return objects.add('WriterTable', {
			get: officeGetters({
				...unoServices('com.sun.star.text.TextTable'),
				Name: name,
				getName: name,
				Rows: rows,
				getRows: rows,
				Columns: columns,
				getColumns: columns,
				CellNames: names,
				getCellNames: names,
				getCellByPosition: ([col, row]) => cell(officeIndex(row), officeIndex(col)),
				getCellByName: ([arg]) => {
					const address = unoString(arg);
					if (!/^[A-Z][1-9][0-9]{0,4}$/.test(address)) throw new VbaHostError(9);
					return cell(Number(address.slice(1)) - 1, address.charCodeAt(0) - 65);
				},
			}),
		});
	};
	const named = (arg?: VbaWireValue) => {
		const name = unoString(arg);
		return model.list().find((item) => item.name === name);
	};
	const tables = () =>
		objects.add('WriterTables', {
			get: officeGetters({
				...unoIndexAccess(model.list, table),
				...unoNames(model.list),
				hasByName: ([arg]) => ({ t: 'boolean', v: !!named(arg) }),
				getByName: ([arg]) => {
					const entry = named(arg);
					if (!entry) throw new VbaHostError(9);
					return table(entry);
				},
			}),
		});
	return { TextTables: tables, getTextTables: tables };
}
