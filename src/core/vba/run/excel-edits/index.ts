/**
 * The members Excel's macro recorder writes most, for `excelVbaHost`: every edit is a command of
 * the workbook's own session. Loaded with a workbook's macros, never with the editor.
 */
import type { ExcelEditExtras } from '../excel-extras';
import { VbaHostError } from '../host-objects';
import { officeLong } from '../office';
import type { VbaWorksheetPort } from '../office-excel';
import { boolean, flag, given, unsupported } from './arguments';
import { borderClasses, borderConstants, borderMembers, rangeBorders } from './borders';
import { raiseCalculate } from './calculate';
import { cellConstants, cellMembers, cells } from './cells';
import {
	clipboard,
	clipboardMembers,
	pasteConstants,
	pasteCopied,
	type ClipboardHost,
} from './clipboard';
import { fillConstants, fillMembers, fills } from './fill';
import {
	filterClasses,
	filterConstants,
	filterRangeMembers,
	filterSheetMembers,
	rangeFilter,
	sheetFilter,
} from './filter';
import { fontConstants, fontExtraMembers, fonts } from './fonts';
import { alignmentConstants, formatMembers, formatting } from './formats';
import { interior } from './interior';
import { complete, properties, type Members } from './members';
import { release, runStates } from './run-state';
import { collectionMembers, sheetClasses, sheetEdits, sheetMembers } from './sheets';
import { sizeMembers, sizes } from './sizes';
import { rangeSort, sortClasses, sortConstants, sortMembers } from './sort';

export const excelEditExtras: ExcelEditExtras = {
	classes: [...borderClasses, ...sheetClasses, ...sortClasses, ...filterClasses],
	members: {
		Range: [
			...formatMembers,
			...borderMembers,
			...sizeMembers,
			...clipboardMembers,
			...cellMembers,
			...fillMembers,
			...sortMembers,
			...filterRangeMembers,
		],
		Font: fontExtraMembers,
		Worksheet: [
			...sheetMembers,
			...filterSheetMembers,
			{ name: 'Paste', call: true, params: ['Destination', 'Link'] },
		],
		Sheets: collectionMembers,
		Worksheets: collectionMembers,
		Application: properties('CutCopyMode DisplayAlerts ScreenUpdating'),
	},
	constants: {
		...alignmentConstants,
		...borderConstants,
		...fontConstants,
		...pasteConstants,
		...cellConstants,
		...fillConstants,
		...sortConstants,
		...filterConstants,
	},
	connect(context) {
		const { range, input, refs, events } = context;
		raiseCalculate(context.objects, input, events);
		const stateOf = runStates();
		const sheets = sheetEdits(context);
		const filters = sheetFilter(context);
		const same = (a: VbaWorksheetPort, b: VbaWorksheetPort | undefined) =>
			(a.identity ?? a) === (b?.identity ?? b);
		const active = () => input.sheets()[input.activeSheet()];
		const host: ClipboardHost = {
			place: (value) => refs.reference(value),
			changed: events.changed,
			removed(sheet, area) {
				context.objects.settle?.(true);
				events.changed(sheet, area);
			},
			follow(sheet, area) {
				if (sheet.select && same(sheet, active()))
					events.select(sheet, () => sheet.select!(area, false, [area]), [area]);
			},
		};
		const application: Members = {
			CutCopyMode: {
				get(_args, run) {
					const { copied } = stateOf(run);
					return copied ? officeLong(copied.cut ? 2 : 1) : boolean(false);
				},
				// Excel ends the copy whatever is written, True included.
				let: (_value, _args, _base, run) => release(stateOf(run)),
			},
			// Nothing a macro does here asks a question, so there is none to skip. A question about
			// something outside the workbook belongs to the editor, which this never reaches.
			DisplayAlerts: {
				get: (_args, run) => boolean(stateOf(run).alerts),
				let: (value, _args, _base, run) => void (stateOf(run).alerts = flag(value)),
			},
			ScreenUpdating: {
				get: (_args, run) => boolean(stateOf(run).updating),
				let: (value, _args, _base, run) => void (stateOf(run).updating = flag(value)),
			},
		};
		return (cls, handler, { sheet, areas, unit } = {}) => {
			if (cls === 'Application') return complete(handler, () => application);
			if (cls === 'Sheets' || cls === 'Worksheets')
				return complete(handler, () => sheets.collection());
			if (!sheet) return handler;
			if (cls === 'Worksheet') {
				sheets.remember(handler, sheet);
				const parent = () => context.worksheet(sheet);
				return complete(handler, () => ({
					...sheets.members(sheet, parent),
					...filters(sheet, parent),
					Paste: {
						run([destination, link], _base, run) {
							if (given(link) && flag(link)) throw unsupported('Worksheet.Paste with Link');
							if (given(destination)) {
								pasteCopied(host, stateOf(run), refs.reference(destination));
								return undefined;
							}
							const picked = same(sheet, active()) && input.selection?.(false);
							if (!picked) throw new VbaHostError(1004);
							pasteCopied(host, stateOf(run), {
								sheet,
								areas: 'start' in picked ? [picked] : picked,
							});
							return undefined;
						},
					},
				}));
			}
			if (!areas) return handler;
			if (cls === 'Font')
				return complete(handler, () => fonts(sheet, areas, input.extras?.characters));
			if (cls === 'Interior') return complete(handler, () => interior(sheet, areas));
			if (cls !== 'Range') return handler;
			return complete(handler, () => {
				const edges = rangeBorders(context, sheet, areas, () => range(sheet, areas));
				return {
					...formatting(sheet, areas),
					Borders: { get: ([index]) => edges.borders(index) },
					BorderAround: { run: edges.around },
					...sizes(sheet, areas, unit, input.edits),
					...clipboard(host, stateOf, sheet, areas),
					...cells(host, stateOf, sheet, areas),
					...fills(host, sheet, areas),
					...rangeSort(refs, sheet, areas),
					...rangeFilter(sheet, areas),
				};
			});
		};
	},
};
