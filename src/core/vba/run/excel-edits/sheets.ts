// Sheets that come, go and change places, and the color of their tabs.
import type { ExcelEditExtras } from '../excel-extras';
import { paletteIndex } from '../excel/interior';
import { resolveColor } from '../../../xlsx/layout/colors';
import type { Color } from '../../../xlsx/model';
import { parseArgbHex } from '../../../color/hex-rgb';
import { color as rgb } from '../excel-format-values';
import { VbaHostError, type VbaHostHandler } from '../host-objects';
import { officeLong } from '../office';
import type { VbaWorksheetPort } from '../office-excel';
import type { VbaHostClass, VbaHostMember } from '../protocol';
import type { VbaWireObject, VbaWireValue } from '../wire';
import { boolean, code, double, given, NULL, TRUE, unsupported } from './arguments';
import { attempt, fail, open } from './edit';
import { themeIndex, tintOf } from './fonts';
import { method, properties, reading, type Members } from './members';

const MAX_ADDED = 255;
const MAX_ANNOUNCED = 10;

export const sheetClasses: VbaHostClass[] = [
	{
		name: 'Tab',
		members: [
			...properties('Color ColorIndex ThemeColor TintAndShade'),
			reading('Parent'),
			reading('Application'),
		],
	},
];
export const sheetMembers: VbaHostMember[] = [
	method('Copy', 'Before After'),
	method('Move', 'Before After'),
	method('Delete'),
	reading('Tab'),
];
export const collectionMembers: VbaHostMember[] = [method('Add', 'Before After Count Type')];

type Context = Parameters<ExcelEditExtras['connect']>[0];

export function sheetEdits({ objects, input, events, application, worksheet }: Context) {
	const ports = new WeakMap<object, VbaWorksheetPort>();
	const host = () => {
		if (!input.edits) throw new VbaHostError(438);
		return input.edits;
	};
	/** Where among all tabs a sheet named by Before or After is. */
	const indexOf = (value: VbaWireValue): number => {
		if (value.t !== 'object' || !value.id) throw new VbaHostError(13);
		const key = objects.objectKey(value.id);
		const port = key && ports.get(key);
		if (!port) throw unsupported('Before or After a sheet that is no worksheet of this workbook');
		return open(port).index;
	};
	/** The place between the tabs, counted before anything moves; undefined when none is named. */
	const place = (before: VbaWireValue | undefined, after: VbaWireValue | undefined) => {
		if (given(before) && given(after)) throw new VbaHostError(1004);
		if (given(before)) return indexOf(before);
		return given(after) ? indexOf(after) + 1 : undefined;
	};
	const named = (index: number): VbaWorksheetPort => {
		const port = input.sheets().find((sheet) => (sheet.index ?? 0) - 1 === index);
		if (!port) throw new VbaHostError(1004);
		return port;
	};
	/** Runs an edit of the sheets, shows the sheet it returns and raises the events of both. */
	const change = (edit: () => number | undefined, added: readonly number[] = []) => {
		const { sheets, show } = host();
		events.switchSheet(() => {
			const shown = attempt(() => sheets(edit));
			for (const index of added) events.emit(named(index), 'NewSheet');
			if (shown !== undefined) show(shown);
		});
	};

	const collection = (): Members => ({
		Add: {
			run([before, after, count, type]) {
				if (code(type, -4167) !== -4167) throw unsupported('Sheets.Add of this Type');
				const times = code(count, 1);
				if (times < 1 || times > MAX_ADDED) throw new VbaHostError(1004);
				// One reply carries only so many events.
				if (times > MAX_ANNOUNCED && events.enabled && objects.expects('newsheet'))
					throw unsupported(`Sheets.Add of more than ${MAX_ANNOUNCED} sheets while events run`);
				const [first] = input.sheets();
				if (!first) throw new VbaHostError(1004);
				const { session, book } = open(first);
				const at = place(before, after) ?? input.activeTab?.() ?? book.activeSheet;
				const added: number[] = [];
				change(() => {
					session.batch('VBA', () => {
						for (let i = 0; i < times; i++) session.addSheet(undefined, at);
					});
					for (let i = times; i-- > 0;) added.push(at + i);
					return at;
				}, added);
				return worksheet(named(at));
			},
		},
	});

	const relocate = (sheet: VbaWorksheetPort, copy: boolean) => ({
		run([before, after]: readonly VbaWireValue[]) {
			const to = place(before, after);
			if (to === undefined)
				throw unsupported(`Worksheet.${copy ? 'Copy' : 'Move'} to a new workbook`);
			const { session, index, sheet: model } = open(sheet);
			change(() => {
				let end = to;
				session.batch('VBA', () => {
					const from = copy ? session.duplicateSheet(index) : index;
					// The copy lies behind its sheet, which moves the place meant when that is later.
					if (copy && to > index) end++;
					if (end > from) end--;
					if (end !== from) session.moveSheet(from, end);
				});
				return model.state === 'visible' ? end : undefined;
			});
			return TRUE;
		},
	});

	const tab = (sheet: VbaWorksheetPort, parent: () => VbaWireObject): VbaWireObject => {
		const handler: VbaHostHandler = {
			get(name) {
				if (name === 'Parent') return parent();
				if (name === 'Application') return application();
				const { sheet: model, book } = open(sheet);
				const color = model.tabColor;
				if (name === 'ColorIndex')
					return officeLong(color ? paletteIndex(color, book.theme) : -4142);
				if (!color) return name === 'Color' ? boolean(false) : NULL;
				if (name === 'TintAndShade') return double(color.tint ?? 0);
				if (name === 'ThemeColor')
					return color.theme === undefined ? NULL : officeLong(color.theme + 1);
				const [r, g, b] = parseArgbHex(resolveColor(color, book.theme, '000000')!)!;
				return double(r | (g << 8) | (b << 16));
			},
			let(name, _args, value) {
				const { session, index, sheet: model, book } = open(sheet);
				if (book.structureLocked) throw fail('The workbook is protected.');
				let color: Color | undefined;
				if (name === 'Color') color = rgb(value, false);
				else if (name === 'ThemeColor') color = { theme: themeIndex(value) };
				else if (name === 'TintAndShade') {
					const tint = tintOf(value);
					if (!model.tabColor || (model.tabColor.tint ?? 0) === tint) return;
					color = { ...model.tabColor, tint };
				} else {
					const position = code(value);
					if (position !== -4142 && position !== -4105) {
						if (position < 1 || position > 56) throw new VbaHostError(1004);
						color = { indexed: position + 7 };
					}
				}
				attempt(() => session.setTabColor(index, color));
			},
		};
		return objects.add('Tab', handler);
	};

	return {
		/** Lets `Before` and `After` find the sheet of this handler. */
		remember: (handler: object, sheet: VbaWorksheetPort) => void ports.set(handler, sheet),
		collection,
		members: (sheet: VbaWorksheetPort, parent: () => VbaWireObject): Members => ({
			Copy: relocate(sheet, true),
			Move: relocate(sheet, false),
			Delete: {
				// The editor can undo it, so nothing is asked, whatever DisplayAlerts says.
				run() {
					const { session, index } = open(sheet);
					change(() => {
						session.deleteSheet(index);
						return undefined;
					});
					return TRUE;
				},
			},
			Tab: { get: () => tab(sheet, parent) },
		}),
	};
}
