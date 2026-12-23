import type { CellRange } from '../../xlsx/address';
import type { CellValue, Font } from '../../xlsx/model';
import type { RangeReferences } from './excel-range';
import type { VbaHostClass, VbaHostMember } from './protocol';
import type { VbaHostObjects } from './host-objects';
import type { VbaWorksheetPort } from './office-excel';
import type { VbaWireObject, VbaWireValue } from './wire';

/**
 * The larger parts of the Excel object model, kept in `ooxml-core/vba/run/excel` so that the
 * Word, PowerPoint and Visio hosts do not carry them. A product passes them to `excelVbaHost`
 * as `extras`; without them the host offers what it always had. Nothing here is a class: the
 * entry reaches this module only by type, so no class is shared between the two bundles except
 * `VbaHostError`, which the entry takes from `ooxml-core/vba/run`.
 */
export interface ExcelFunctionExtras {
	readonly members: readonly VbaHostMember[];
	/** `strict` is WorksheetFunction: an error value raises 1004, else it is returned. */
	call(
		name: string,
		args: readonly VbaWireValue[],
		context: {
			refs: RangeReferences;
			evaluate?: (formula: string) => CellValue[][];
			strict: boolean;
		},
	): VbaWireValue;
}

export interface ExcelInteriorExtras {
	readonly members: readonly string[];
	readonly constants: Readonly<Record<string, number>>;
	read(
		sheet: VbaWorksheetPort,
		field: string,
		common: (read: (area: CellRange) => VbaWireValue) => VbaWireValue,
	): VbaWireValue;
	write(
		sheet: VbaWorksheetPort,
		areas: readonly CellRange[],
		field: string,
		value: VbaWireValue,
	): void;
}

export interface ExcelCharactersExtras {
	readonly classes: readonly VbaHostClass[];
	/** The `Range.Characters(Start, Length)` member. */
	readonly member: VbaHostMember;
	create(context: {
		objects: VbaHostObjects;
		sheet: VbaWorksheetPort;
		areas: readonly CellRange[];
		args: readonly VbaWireValue[];
		readOnly(): boolean;
		application(): VbaWireObject;
		parent(): VbaWireObject;
	}): VbaWireObject;
	/** The fonts of a text cell's runs, or undefined for a cell with one font. */
	runFonts(sheet: VbaWorksheetPort, row: number, col: number): readonly Font[] | undefined;
	/** Sets `change` on the runs in `areas`, which keep their other font properties. */
	setRunFonts(sheet: VbaWorksheetPort, areas: readonly CellRange[], change: Partial<Font>): void;
}

export interface ExcelHostExtras {
	readonly characters?: ExcelCharactersExtras;
	readonly functions?: ExcelFunctionExtras;
	readonly interior?: ExcelInteriorExtras;
}
