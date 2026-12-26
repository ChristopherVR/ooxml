import type { CellRange } from '../../xlsx/address';
import type { EditSession } from '../../xlsx/edit/types';
import type { CellStyle, CellValue, Font, Workbook, Worksheet } from '../../xlsx/model';
import type { ExcelBookInput } from './excel-book';
import type { excelEvents } from './excel-events';
import type { RangeReferences, RangeUnit } from './excel-range';
import type { VbaHostClass, VbaHostMember } from './protocol';
import type { VbaHostHandler, VbaHostObjects } from './host-objects';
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

/** An open sheet a macro may change now, as the editor's own commands see it. */
export interface ExcelSheetEdit {
	readonly session: EditSession;
	readonly index: number;
	readonly sheet: Worksheet;
	readonly book: Workbook;
}

/** What a host lends the recorded members besides its sheets. */
export interface ExcelBookEdits {
	/** Runs an edit that adds, removes or orders sheets, without ending the macro that asked for it. */
	sheets<T>(edit: () => T): T;
	/** Shows a sheet by its index among all tabs. */
	show(index: number): void;
	/** The width of a text in pixels, for AutoFit; an estimate is used without it. */
	measure?(text: string, style: CellStyle): number;
}

/** What a handler stands for, so that further members can be answered for it. */
export interface ExcelEditOwner {
	readonly sheet?: VbaWorksheetPort;
	readonly areas?: readonly CellRange[];
	readonly unit?: RangeUnit;
}

/** Completes a handler of the base host in place and returns it. */
export type ExcelExtend = <T extends VbaHostHandler>(
	cls: string,
	handler: T,
	owner?: ExcelEditOwner,
) => T;

/** The members the macro recorder writes, which edit through the session's own commands. */
export interface ExcelEditExtras {
	readonly classes: readonly VbaHostClass[];
	/** Members of classes the base host declares; one of the same name takes its place. */
	readonly members: Readonly<Record<string, readonly VbaHostMember[]>>;
	readonly constants: Readonly<Record<string, number>>;
	connect(context: {
		readonly objects: VbaHostObjects;
		readonly refs: RangeReferences;
		readonly input: ExcelBookInput;
		readonly events: ReturnType<typeof excelEvents>;
		application(): VbaWireObject;
		worksheet(sheet: VbaWorksheetPort): VbaWireObject;
		range(sheet: VbaWorksheetPort, areas: readonly CellRange[]): VbaWireObject;
	}): ExcelExtend;
}

export interface ExcelHostExtras {
	readonly characters?: ExcelCharactersExtras;
	readonly edits?: ExcelEditExtras;
	readonly functions?: ExcelFunctionExtras;
	readonly interior?: ExcelInteriorExtras;
}
