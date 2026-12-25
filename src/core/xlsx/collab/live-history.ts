// Carries the undo and redo steps of the user past a version that others wrote. A step stays when
// taking it back cannot undo what they wrote: it touches other places, and those move with their
// rows, columns and sheets. The first step that cannot follow goes with every older one, since
// those build on its state.
import type { CellRange } from '../address';
import { putCell } from '../cells';
import type { Cell, Workbook, Worksheet } from '../model';
import { shiftFormula } from '../edit/deps';
import { cloneCell } from '../edit/clone-cell';
import type { AxisShift } from '../edit/range-math';
import { applyAxisShift } from '../edit/structure';
import type { EditContext } from '../edit/context';
import {
	SETTING_KEYS,
	type HistoryEntry,
	type HistoryStep,
	type SheetPart,
	type Snapshot,
} from '../edit/history';
import { alike } from './live-alike';
import {
	insertedLines,
	inverse,
	StepFrame,
	type SheetRename,
	type SheetShift,
	type SheetUnclear,
} from './live-frames';
import type { TouchedSheet } from './live-touched';

export interface AdoptedVersion {
	readonly shifts: readonly SheetShift[];
	readonly unclear: readonly SheetUnclear[];
	/** The names the sheets had. */
	readonly names: readonly string[];
	readonly renames: readonly SheetRename[];
	/** Where the sheet at an index is now; undefined when it is gone. */
	readonly indexOf: (sheet: number) => number | undefined;
	/** What others wrote on the sheet that was at an index. */
	readonly touched: (sheet: number) => TouchedSheet;
	/** The formulas others wrote or that read cells they moved, those of names included. */
	readonly formulas: readonly { readonly sheet: string; readonly formula: string }[];
	/** Workbook settings others changed, `definedNames` included. */
	readonly settings: ReadonlySet<string>;
	/** A sheet, a table or a name that formulas of a step can read is gone or called otherwise. */
	readonly isNamingLost: boolean;
	readonly hasSlicers: boolean;
}

/** More work than this on one version, and the older steps go. */
const MAX_WORK = 500_000;

/** Parts that the model holds whole, without references into the package. */
const MODEL_PARTS = new Set<SheetPart>([
	'autoFilter',
	'columns',
	'conditionalFormats',
	'dataValidations',
	'defaultColWidth',
	'hyperlinks',
	'ignoredErrors',
	'keptRules',
	'merges',
	'pageSetup',
	'printOptions',
	'protection',
	'rowInfo',
	'scenarios',
	'sortState',
	'state',
	'tabColor',
	'view',
]);
/** Those that name no row, column or cell. */
const PLACELESS = new Set<SheetPart>([
	'defaultColWidth',
	'printOptions',
	'protection',
	'state',
	'tabColor',
]);
/** Parts that give a meaning to the cells under them. */
const CELL_OWNERS: readonly SheetPart[] = ['dataTables', 'merges', 'pivotTables', 'tables'];
/** Parts that the user's insertion on the sheet does not have to be taken back around. */
const BESIDE_LINES = new Set<SheetPart>([
	...PLACELESS,
	'codeName',
	'name',
	'partName',
	'sheetId',
	'sourceShifts',
	'view',
]);
const PACKAGE_BOUND =
	/"(?:dxfId|sourceXml|xml|\w*[pP]artName|relId)":|\br:(?:id|embed|link|pict)\b/u;

/** The step cannot be taken back any more. */
class Lost extends Error {}

type Cells = [number, number, Cell][];
type Kind<K extends Snapshot['kind']> = Extract<Snapshot, { kind: K }>;

interface Insertion {
	sheet: number;
	shift: AxisShift;
	cells: Cells;
}

/**
 * Rows or columns the user inserted: they are taken back by deleting the lines, not by putting old
 * metadata back.
 */
class CarriedInsertion implements Kind<'carried'> {
	readonly kind = 'carried';
	constructor(
		readonly inserted: Insertion,
		readonly isUndo: boolean,
	) {}
	restore(workbook: Workbook): void {
		const { sheet: index, shift, cells } = this.inserted;
		const sheet = workbook.sheets[index];
		if (!sheet) return;
		applyAxisShift({ workbook } as EditContext, sheet, this.isUndo ? inverse(shift) : shift);
		if (this.isUndo) return;
		for (const [row, col, cell] of cells) putCell(sheet, row, col, cloneCell(cell));
	}
}

/** Workbook settings: those the step did not change stay as others have set them since. */
class CarriedMeta implements Kind<'carried'> {
	readonly kind = 'carried';
	constructor(
		readonly meta: Kind<'meta'>,
		readonly keys: readonly (keyof Workbook)[],
	) {}
	restore(workbook: Workbook): void {
		const { definedNames, activeSheet, settings } = this.meta;
		workbook.activeSheet = activeSheet;
		const values: Partial<Workbook> = { ...settings, definedNames: structuredClone(definedNames) };
		const target = workbook as unknown as Record<string, unknown>;
		for (const key of this.keys)
			if (values[key] === undefined) delete target[key];
			else target[key] = values[key];
	}
}

class Carrier {
	#work = 0;
	/** What others wrote, as it reads before the insertions of the user seen so far. */
	#formulas: AdoptedVersion['formulas'];

	constructor(
		readonly version: AdoptedVersion,
		readonly frame: StepFrame,
		readonly isUndone: boolean,
	) {
		this.#formulas = version.formulas;
	}

	readonly spend = (work: number): void => {
		this.#work += work + 1;
		if (this.#work > MAX_WORK) throw new Lost();
	};

	#sheet(index: number): number {
		const now = this.version.indexOf(index);
		if (now === undefined) throw new Lost();
		return now;
	}

	/** The range on screen now. Lost where it may as well be on the lines beside it. */
	#shown(sheet: number, range: CellRange): CellRange | undefined {
		if (this.frame.isUnclear(sheet, range)) throw new Lost();
		return this.frame.shown(sheet, range);
	}

	/** The range where it is now, untouched by others; undefined when they deleted it. */
	#range(sheet: number, range: CellRange): CellRange | undefined {
		const shown = this.#shown(sheet, range);
		if (!shown) return undefined;
		if (this.version.touched(sheet).overlaps(shown, this.spend)) throw new Lost();
		return this.frame.stored(sheet, shown);
	}

	#cells(sheet: number, cells: Cells): Cells {
		this.spend(cells.length);
		const moves = this.frame.moves(sheet);
		const at = this.frame.mapper(sheet);
		const out: Cells = [];
		for (const [row, col, cell] of cells) {
			// These point into the package the cell was read from.
			if (cell.valueMetadata ?? cell.cellMetadata ?? cell.inCellPicture ?? cell.phonetic)
				throw new Lost();
			const [r, c] = moves ? [at('row', row), at('col', col)] : [row, col];
			if (r === undefined || c === undefined) continue;
			out.push([r, c, this.#content(sheet, cell)]);
		}
		return out;
	}

	#content(sheet: number, cell: Cell): Cell {
		const { formula, arrayRange } = cell;
		if (formula === undefined && !arrayRange) return cell;
		if (this.version.isNamingLost && formula !== undefined && /[![]/u.test(formula))
			throw new Lost();
		const next = { ...cell };
		this.spend(20 * this.version.shifts.length);
		if (formula !== undefined) next.formula = this.frame.formula(formula, sheet);
		if (arrayRange) {
			const shown = this.#shown(sheet, arrayRange);
			const moved = shown && this.frame.stored(sheet, shown);
			if (!moved) throw new Lost();
			next.arrayRange = moved;
		}
		return next;
	}

	#cellEntry(before: Kind<'cells'>, after: Kind<'cells'>): HistoryEntry | undefined {
		const index = before.sheet;
		const sheet = this.#sheet(index);
		const { parts } = this.version.touched(index);
		// Others may have made a header or a merged cell of one that the step writes.
		if (CELL_OWNERS.some((part) => parts.has(part))) throw new Lost();
		const ranges = before.ranges.flatMap((range) => this.#range(index, range) ?? []);
		if (!ranges.length) return undefined;
		return {
			before: { kind: 'cells', sheet, ranges, cells: this.#cells(index, before.cells) },
			after: { kind: 'cells', sheet, ranges, cells: this.#cells(index, after.cells) },
		};
	}

	#rowEntry(before: Kind<'rowInfo'>, after: Kind<'rowInfo'>): HistoryEntry {
		const index = before.sheet;
		const sheet = this.#sheet(index);
		const at = this.frame.mapper(index);
		const { rows: touched } = this.version.touched(index);
		const move = (rows: typeof before.rows): typeof before.rows => {
			this.spend(rows.length);
			return rows.flatMap(([row, info]) => {
				const shown = this.#shown(index, {
					start: { row, col: 0 },
					end: { row, col: 0 },
				});
				if (shown && touched.has(shown.start.row)) throw new Lost();
				const now = at('row', row);
				return now === undefined ? [] : [[now, info] as (typeof rows)[number]];
			});
		};
		return {
			before: { kind: 'rowInfo', sheet, rows: move(before.rows) },
			after: { kind: 'rowInfo', sheet, rows: move(after.rows) },
		};
	}

	#partEntry(before: Kind<'parts'>, after: Kind<'parts'>): HistoryEntry | undefined {
		const sheet = this.#sheet(before.sheet);
		const touched = this.version.touched(before.sheet);
		const { shifts } = this.version;
		// What the step left as it was stays as others have it now.
		const parts = before.parts.filter((part) => {
			const [old, now] = [before.data[part], after.data[part]];
			this.spend(old instanceof Map ? old.size : Array.isArray(old) ? old.length : 1);
			return !alike(old, now);
		});
		if (!parts.length) return undefined;
		const keep = ({ data }: Kind<'parts'>): Snapshot => {
			const kept: Record<string, unknown> = {};
			for (const part of parts) {
				const isTouched = part === 'rowInfo' ? touched.rows.size > 0 : touched.parts.has(part);
				if (isTouched || !MODEL_PARTS.has(part) || (shifts.length && !PLACELESS.has(part)))
					throw new Lost();
				const value = data[part];
				if (value === undefined) continue;
				if (!(value instanceof Map) && PACKAGE_BOUND.test(JSON.stringify(value) ?? ''))
					throw new Lost();
				kept[part] = value;
			}
			return { kind: 'parts', sheet, parts, data: kept as Partial<Worksheet> };
		};
		return { before: keep(before), after: keep(after) };
	}

	#metaEntry(before: Kind<'meta'>, after: Kind<'meta'>): HistoryEntry | undefined {
		const { version } = this;
		const changed: (keyof Workbook)[] = SETTING_KEYS.filter(
			(key) => !alike(before.settings?.[key], after.settings?.[key]),
		);
		if (
			changed.some(
				(key) => version.settings.has(key) || key === 'slicers' || key.startsWith('data'),
			)
		)
			throw new Lost();
		if (!alike(before.definedNames, after.definedNames)) {
			if (
				version.settings.has('definedNames') ||
				version.shifts.length ||
				version.renames.length ||
				version.isNamingLost ||
				version.names.some((_, index) => version.indexOf(index) !== index)
			)
				throw new Lost();
			changed.push('definedNames');
		}
		if (!changed.length) return undefined;
		const keep = (meta: Kind<'meta'>): Snapshot =>
			new CarriedMeta({ ...meta, activeSheet: version.indexOf(meta.activeSheet) ?? 0 }, changed);
		return { before: keep(before), after: keep(after) };
	}

	/** Taking lines away must leave alone what others wrote about them. */
	#requireWithout(index: number, shift: AxisShift): void {
		const { version } = this;
		const isBeside = (part: SheetPart) =>
			BESIDE_LINES.has(part) || (part === 'columns' && shift.axis === 'row');
		if ([...version.touched(index).parts].some((part) => !isBeside(part))) throw new Lost();
		const name = version.names[index] ?? '';
		const own = version.renames.find(({ from }) => from === name)?.to ?? name;
		this.#formulas = this.#formulas.map(({ sheet, formula }) => {
			this.spend(20);
			const without = shiftFormula(formula, sheet, { sheet: own, ...inverse(shift) });
			if (shiftFormula(without, sheet, { sheet: own, ...shift }) !== formula) throw new Lost();
			return { sheet, formula: without };
		});
	}

	/** The user inserted rows or columns: undoing it deletes them wherever they are now. */
	#insertion({ sheet: index, shift, cells }: Insertion): HistoryEntry {
		const { version, frame } = this;
		if (this.isUndone || shift.count < 0 || version.hasSlicers) throw new Lost();
		const sheet = this.#sheet(index);
		const lines = insertedLines(shift);
		const shown = this.#shown(index, lines);
		const touched = version.touched(index);
		if (!shown || touched.overlaps(shown, this.spend)) throw new Lost();
		if (shift.axis === 'row')
			for (const row of touched.rows)
				if (row >= shown.start.row && row <= shown.end.row) throw new Lost();
		const stored = frame.stored(index, shown);
		if (!stored) throw new Lost();
		const { axis } = shift;
		// Others inserted into the lines, or deleted some of them.
		if (stored.end[axis] - stored.start[axis] + 1 !== shift.count) throw new Lost();
		const now = { ...shift, at: stored.start[axis] };
		this.#requireWithout(index, now);
		const created = this.#cells(index, cells);
		frame.push({ sheet: index, shift }, now);
		const inserted = { sheet, shift: now, cells: created };
		return {
			before: new CarriedInsertion(inserted, true),
			after: new CarriedInsertion(inserted, false),
		};
	}

	entry({ before, after }: HistoryEntry): HistoryEntry | undefined {
		if (before.kind === 'cells' && after.kind === 'cells') return this.#cellEntry(before, after);
		if (before.kind === 'rowInfo' && after.kind === 'rowInfo') return this.#rowEntry(before, after);
		if (before.kind === 'parts' && after.kind === 'parts') return this.#partEntry(before, after);
		if (before.kind === 'meta' && after.kind === 'meta') return this.#metaEntry(before, after);
		if (before instanceof CarriedMeta && after instanceof CarriedMeta)
			return this.#metaEntry(before.meta, after.meta);
		if (after instanceof CarriedInsertion) return this.#insertion(after.inserted);
		if (after.kind === 'shift' && !after.spec.band)
			return this.#insertion({ ...after.spec, cells: after.cells });
		throw new Lost();
	}

	step(step: HistoryStep): HistoryEntry[] {
		const isInsertion = step.entries.some(
			({ after }) => after.kind === 'shift' || after instanceof CarriedInsertion,
		);
		if (isInsertion && step.entries.length > 1) throw new Lost();
		return step.entries.flatMap((entry) => this.entry(entry) ?? []);
	}
}

/** Rewrites `steps` (the oldest first) in place. */
export function carrySteps(steps: HistoryStep[], isUndone: boolean, version: AdoptedVersion): void {
	const frame = new StepFrame(version.shifts, version.names, version.renames, version.unclear);
	const carrier = new Carrier(version, frame, isUndone);
	const kept: HistoryStep[] = [];
	for (const step of [...steps].reverse()) {
		try {
			const entries = carrier.step(step);
			// Others deleted all it changed: there is nothing left to take back.
			if (!entries.length) continue;
			const { calc: _calc, merge: _merge, ...rest } = step;
			kept.push({ ...rest, entries });
		} catch (error) {
			if (!(error instanceof Lost)) throw error;
			break;
		}
	}
	steps.splice(0, steps.length, ...kept.reverse());
}
