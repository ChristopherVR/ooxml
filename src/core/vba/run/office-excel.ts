import type { CellAddress, CellRange } from '../../xlsx/address';
import type { RangeSearch } from '../../xlsx/edit/range-search';
import { findConstants } from './excel-find';
import { excelEvents, type ExcelApplicationState } from './excel-events';
import type { ExcelSheetEdit } from './excel-extras';
import { excelFunctions } from './excel-functions';
import { specialCellConstants } from './excel-special-cells';
import { combineRanges, unionAreas } from './excel-areas';
import { xlDirection } from './excel-range-object';
import { underlineConstants } from './excel-format';
import type { StylePatch } from '../../xlsx/styles';
import type {
	CellStyle,
	CellValue,
	RichTextRun,
	ColumnInfo,
	Font,
	RowInfo,
	SheetState,
	ThemePalette,
} from '../../xlsx/model';
import { excelBook, type ExcelBook, type ExcelBookInput } from './excel-book';
import { namedArea } from './excel-names';
import { defineExcelClasses } from './excel-classes';
import { linkedBook, type ExcelLinkedBook } from './excel-linked';
import { sheetTypes } from './excel-sheets';
import { excelFlag } from './excel-groups';
import { RangeReferences, referenceStyles } from './excel-range';
import { VbaHostError } from './host-objects';
import {
	officeCollection,
	officeGetters,
	officeItem,
	officeText,
	type VbaOfficeHost,
} from './office';
import type { VbaWireObject, VbaWireValue } from './wire';

export interface VbaWorksheetPort {
	/** Stable handle when a host creates a new port on each collection access. */
	readonly identity?: object;
	readonly name: string;
	readonly codeName?: string;
	readonly index?: number;
	readonly state?: SheetState;
	readonly protected?: boolean;
	rename?(name: string): void;
	setVisible?(state: SheetState): void;
	activate?(): void;
	select?(range: CellRange, activate: boolean, areas?: readonly CellRange[]): void;
	batch?(apply: () => void): void;
	usedRange?(): CellRange | undefined;
	/** Sparse row and column layout for SpecialCells(xlCellTypeVisible). */
	visibility?(): {
		rowInfo: ReadonlyMap<number, RowInfo>;
		columns: readonly ColumnInfo[];
		hiddenByDefault?: boolean;
	};
	currentRegion?(cell: CellAddress): CellRange;
	find?(
		area: CellRange,
		query: RangeSearch,
		after: CellAddress,
		previous: boolean,
	): CellAddress | undefined;
	end?(cell: CellAddress, key: 'ctrlUp' | 'ctrlDown' | 'ctrlLeft' | 'ctrlRight'): CellAddress;
	formula?(row: number, col: number): string | undefined;
	formulaR1C1?(row: number, col: number): string | undefined;
	numberFormat?(row: number, col: number): string;
	/** The effective cell format and its workbook defaults. */
	cellStyle?(
		row: number,
		col: number,
	): { style: CellStyle; defaultFont: Font; theme: ThemePalette };
	/** Apply only the supplied fields, retaining unrelated formats and cell values. */
	applyStyle?(range: CellRange, patch: StylePatch): void;
	/** The text and runs of a text cell; undefined for a formula, a number or an empty cell. */
	richText?(
		row: number,
		col: number,
	): { text: string; runs?: readonly RichTextRun[] | undefined } | undefined;
	/** Replaces the runs of a text cell (they spell its text), or removes them. */
	setRichText?(row: number, col: number, runs: readonly RichTextRun[] | undefined): void;
	clearFormats?(range: CellRange): void;
	setNumberFormat?(range: CellRange, code: string): void;
	groups?(range: CellRange, kind: 'array' | 'merge'): readonly CellRange[];
	merge?(range: CellRange, mode: 'across' | 'merge' | 'unmerge'): void;
	protection?(row: number, col: number, key: 'locked' | 'hidden'): boolean;
	text?(row: number, col: number): string;
	read(row: number, col: number): CellValue;
	write(range: CellRange, values: CellValue[][]): void;
	writeFormulas?(
		range: CellRange,
		values: CellValue[][],
		options: { fill: boolean; r1c1: boolean; dynamic: boolean },
	): void;
	clearContents?(range: CellRange): void;
	/**
	 * The sheet as the editor's commands change it, for `extras.edits`. It throws when a macro may
	 * not change the workbook now: read-only, shared, closed or replaced.
	 */
	edit?(): ExcelSheetEdit;
}

/** The open workbook, its visible sheet and bounded A1 cell values. */
export function excelVbaHost(
	input: ExcelBookInput & {
		/**
		 * Evaluates a formula of this workbook for the larger worksheet functions in `extras`. It sees
		 * only this workbook's cells; the host must refuse (throw) once the workbook is not the open one.
		 */
		readonly evaluate?: (formula: string) => CellValue[][];
		/** The workbook the project belongs to, when a button of this one runs a macro of another. */
		readonly linked?: ExcelLinkedBook;
		/** Shared by the hosts of one editor, so a linked macro can turn events off for this workbook. */
		readonly application?: ExcelApplicationState;
	},
): VbaOfficeHost {
	return (objects) => {
		defineExcelClasses(objects, input.extras);
		const other = input.linked && linkedBook(input.linked);
		const bookOf = (sheet: VbaWorksheetPort): ExcelBook => (other?.owns(sheet) ? project : active);
		const refs = new RangeReferences(objects, (sheet, name) =>
			namedArea(bookOf(sheet).input, sheet, name),
		);
		const multiple = (sheet: VbaWorksheetPort, areas: readonly CellRange[]): VbaWireObject =>
			bookOf(sheet).multiple(sheet, areas);
		// Only the workbook on screen changes, so only its sheets raise events.
		const events = excelEvents(
			objects,
			input,
			() => active.workbook,
			(sheet) => bookOf(sheet).tabs.wrap(sheet),
			multiple,
		);
		const app = (): VbaWireObject => application;
		const active: ExcelBook = excelBook(objects, refs, input, app, events);
		const project: ExcelBook = other
			? excelBook(
					objects,
					refs,
					{ ...other.input, ...(input.extras ? { extras: input.extras } : {}) },
					app,
					events,
				)
			: active;
		const { tabs, workbook } = active;
		/** A formula names a sheet but no workbook, so its ranges must all be of one. */
		const evaluator = (args: readonly VbaWireValue[]) => {
			const books = new Set(
				args.flatMap((arg) =>
					arg.t === 'object' && arg.id ? [bookOf(refs.reference(arg).sheet)] : [],
				),
			);
			if (books.size > 1) throw new VbaHostError(1004);
			return books.has(project) && other ? input.linked?.evaluate : input.evaluate;
		};
		const functions = excelFunctions(
			objects,
			refs,
			(sheet, area) => bookOf(sheet).range(sheet, area),
			input.extras?.functions,
			evaluator,
		);
		const currentSheet = () => {
			if (input.isAddin?.()) throw new VbaHostError(91);
			const sheet = input.sheets()[input.activeSheet()];
			if (!sheet) throw new VbaHostError(91);
			return sheet;
		};
		const selection = (activeCell: boolean) => {
			const area = input.selection?.(activeCell);
			if (!area) throw new VbaHostError(1004);
			return 'start' in area
				? active.range(currentSheet(), area)
				: active.multiple(currentSheet(), unionAreas(area));
		};
		// An installed add-in is ThisWorkbook. Its caller's workbook is outside
		// this host, so never redirect an implicit write into the add-in itself.
		const activeWorkbook: VbaWireObject = input.isAddin?.() ? { t: 'object', id: null } : workbook;
		const listed = (book: ExcelBook) =>
			book.input.isAddin?.() ? [] : [{ name: book.input.name(), workbook: book.workbook }];
		const open = () => [...listed(active), ...(project === active ? [] : listed(project))];
		const openBook = (book: { readonly workbook: VbaWireObject }) => book.workbook;
		const workbooks = officeCollection(objects, 'Workbooks', open, openBook, {
			getters: { Application: app, Parent: app },
		});
		const visible =
			(get: (args: readonly VbaWireValue[]) => VbaWireValue) => (args: readonly VbaWireValue[]) => {
				if (input.isAddin?.()) throw new VbaHostError(91);
				return get(args);
			};
		const application: VbaWireObject = objects.add(
			'Application',
			active.extend('Application', {
				let: (member, args, value) => {
					if (member === 'EnableEvents') {
						events.enabled = excelFlag(value);
						return;
					}
					return active.assign(currentSheet)(member, args, value);
				},
				get: officeGetters({
					Name: () => officeText('Microsoft Excel'),
					EnableEvents: () => ({ t: 'boolean', v: events.enabled }),
					...functions,
					Selection: () => selection(false),
					Union: (args) => combineRanges(refs, args, false, multiple),
					Intersect: (args) => combineRanges(refs, args, true, multiple),
					ActiveCell: () => selection(true),
					ActiveWorkbook: () => activeWorkbook,
					Workbooks: ([index]) =>
						index && index.t !== 'missing' ? officeItem(open(), index, openBook) : workbooks,
					ThisWorkbook: () => project.workbook,
					Names: visible(active.names()),
					ActiveSheet: () =>
						input.isAddin?.() ? { t: 'object', id: null } : tabs.getters.ActiveSheet(),
					Sheets: visible(tabs.getters.Sheets),
					Charts: visible(tabs.getters.Charts),
					Worksheets: visible(tabs.getters.Worksheets),
					...active.sheetRanges(currentSheet),
				}),
			}),
		);
		return {
			constants: objects.defineEnum({
				xlSheetVisible: -1,
				xlSheetHidden: 0,
				xlSheetVeryHidden: 2,
				...xlDirection,
				...underlineConstants,
				...input.extras?.interior?.constants,
				...input.extras?.edits?.constants,
				...referenceStyles,
				...sheetTypes,
				...findConstants,
				...specialCellConstants,
			}),
			globals: [
				{ name: 'Application', object: application },
				...(activeWorkbook.id ? [{ name: 'ActiveWorkbook', object: activeWorkbook }] : []),
			],
			globalObject: application,
			documentObject: project.tabs.documentObject,
			worksheetEvents: events.worksheetEvents,
			workbookEvents: events.workbookEvents,
		};
	};
}
