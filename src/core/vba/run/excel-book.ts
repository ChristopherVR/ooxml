import type { DefinedName } from '../../xlsx/model';
import { unionAreas } from './excel-areas';
import type { excelEvents } from './excel-events';
import type { ExcelHostExtras } from './excel-extras';
import { excelFlag } from './excel-groups';
import { excelNames } from './excel-names';
import { excelRanges } from './excel-range-object';
import type { RangeReferences } from './excel-range';
import { excelSheets, sheetTypes, sheetVisibility, type CarriedTab } from './excel-sheets';
import { VbaHostError, type VbaHostObjects } from './host-objects';
import { officeGetters, officeIndex, officeLong, officeText } from './office';
import type { VbaWorksheetPort } from './office-excel';
import type { VbaWireObject } from './wire';

/** One workbook of the host: its tabs, names and ranges behind the shared Application. */
export interface ExcelBookInput {
	readonly name: () => string;
	readonly codeName?: () => string;
	readonly sheets: () => readonly VbaWorksheetPort[];
	/** Tabs without a grid, and the zero-based active index among all tabs. */
	readonly carriedTabs?: () => readonly CarriedTab[];
	readonly activeTab?: () => number;
	readonly names?: () => readonly DefinedName[];
	readonly activeSheet: () => number;
	readonly readOnly: () => boolean;
	readonly isAddin?: () => boolean;
	readonly extras?: ExcelHostExtras;
}

export type ExcelBook = ReturnType<typeof excelBook>;

export function excelBook(
	objects: VbaHostObjects,
	refs: RangeReferences,
	input: ExcelBookInput,
	application: () => VbaWireObject,
	events: ReturnType<typeof excelEvents>,
) {
	const { range, multiple, sheetRanges, assign } = excelRanges(
		objects,
		refs,
		input,
		application,
		(sheet): VbaWireObject => tabs.wrap(sheet),
		events,
	);
	const names = excelNames(objects, input, {
		application,
		workbook: () => workbook,
		worksheet: (sheet) => tabs.wrap(sheet),
		range: (sheet, area) => range(sheet, area),
	});
	const worksheet = (sheet: VbaWorksheetPort): VbaWireObject =>
		objects.add('Worksheet', {
			let: (member, args, value) => {
				if (input.readOnly()) throw new VbaHostError(1004);
				if (member === 'Name') {
					if (!sheet.rename) throw new VbaHostError(438);
					if (value.t !== 'string') throw new VbaHostError(13);
					return sheet.rename(value.v);
				}
				if (member === 'Visible') {
					if (!sheet.setVisible) throw new VbaHostError(438);
					const flag = value.t === 'boolean' ? (value.v ? -1 : 0) : officeIndex(value);
					if (![-1, 0, 2].includes(flag)) throw new VbaHostError(1004);
					return events.switchSheet(() =>
						sheet.setVisible!(flag === -1 ? 'visible' : flag ? 'veryHidden' : 'hidden'),
					);
				}
				return assign(() => sheet)(member, args, value);
			},
			call: (_member, [replace]) => {
				if (!sheet.activate) throw new VbaHostError(438);
				if (replace && replace.t !== 'missing' && !excelFlag(replace)) throw new VbaHostError(1004);
				events.switchSheet(() => sheet.activate!());
				return undefined;
			},
			get: officeGetters({
				Name: () => officeText(sheet.name),
				CodeName: () => officeText(sheet.codeName ?? ''),
				Application: application,
				Parent: () => workbook,
				Index: () => {
					const index =
						sheet.index ??
						input.sheets().findIndex((s) => (s.identity ?? s) === (sheet.identity ?? sheet)) + 1;
					if (index < 1) throw new VbaHostError(1004);
					return officeLong(index);
				},
				Visible: () => sheetVisibility(sheet.state),
				Type: () => officeLong(sheetTypes.xlWorksheet),
				ProtectContents: () => ({ t: 'boolean', v: !!sheet.protected }),
				Names: names(sheet),
				UsedRange: () => {
					if (!sheet.usedRange) throw new VbaHostError(438);
					const origin = { row: 0, col: 0 };
					return range(sheet, sheet.usedRange() ?? { start: origin, end: origin });
				},
				...sheetRanges(() => sheet),
			}),
		});
	const tabs = excelSheets(objects, input, worksheet, () => workbook, application);
	const workbook: VbaWireObject = objects.add('Workbook', {
		get: officeGetters({
			Name: () => officeText(input.name()),
			Application: application,
			ReadOnly: () => ({ t: 'boolean', v: input.readOnly() }),
			IsAddin: () => ({ t: 'boolean', v: !!input.isAddin?.() }),
			Names: names(),
			CodeName: () => officeText(input.codeName?.() ?? 'ThisWorkbook'),
			...tabs.getters,
		}),
	});
	return {
		input,
		workbook,
		tabs,
		names,
		range,
		sheetRanges,
		assign,
		/** One range, or the areas of several as Excel joins them. */
		multiple: (sheet: VbaWorksheetPort, areas: Parameters<typeof unionAreas>[0]) =>
			multiple(sheet, areas),
	};
}
