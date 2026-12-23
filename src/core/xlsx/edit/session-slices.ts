// A recalculation an edit started may outlast its time slice (`EditSessionOptions.calculationSlice`).
// This keeps track of it for the session: what it announces when it ends, which edits may join it
// and which calls have to wait for its values.
import { type CellRange, normalizeRange } from '../address';
import type { Workbook, Worksheet } from '../model';
import { notePausedCalculation } from '../pending-calculation';
import { styleAt } from '../styles';
import type { SessionCalculator } from './session-calc';
import type { EditSession, SessionCalculation, WorkbookChange } from './types';

/**
 * Session methods that read no formula result, so a paused calculation can stay paused: edits
 * among them join it (when `mayMerge` allows). Every other method finishes it first.
 */
const NEEDS_NO_RESULTS: ReadonlySet<string> = new Set<keyof EditSession>([
	'applyExternal',
	'applyStyle',
	'arrayFormulas',
	'autoRecalc',
	'calculateNow',
	'calculateSheet',
	'canRedo',
	'canUndo',
	'clearRange',
	'deleteColumns',
	'deleteRows',
	'insertColumns',
	'insertRows',
	'onChange',
	'prepareCalculation',
	'redo',
	'redoLabel',
	'renameSheet',
	'setBorders',
	'setCellInput',
	'setCellRichText',
	'setCellValue',
	'setComment',
	'setCommentReply',
	'setCommentResolved',
	'setFreeze',
	'setHidden',
	'setRangeFormulas',
	'setRangeValues',
	'setReferenceStyle',
	'setSheetView',
	'setSplit',
	'setTabColor',
	'setViewState',
	'undo',
	'undoLabel',
	// Finishes only when a rule applies to the cell.
	'validate',
]);

/** Whether re-fitting the rows of an edit would measure the text of a formula result. */
function fitsFormulaText(
	workbook: Workbook,
	sheet: Worksheet,
	ranges: readonly CellRange[],
): boolean {
	const spans = ranges.map(normalizeRange);
	for (const [row, cells] of sheet.rows) {
		if (!spans.some((r) => row >= r.start.row && row <= r.end.row)) continue;
		for (const cell of cells.values())
			if (
				cell.formula !== undefined &&
				(cell.value === null || styleAt(workbook, cell.styleId).alignment?.wrapText)
			)
				return true;
	}
	return false;
}

export interface SliceHost {
	workbook: Workbook;
	calculator: SessionCalculator;
	emit: (change: WorkbookChange) => void;
	/** Updates what is computed from the results (data tables). */
	settled: () => void;
	/** True while a local edit step is open: its cells and the graph differ. */
	busy: () => boolean;
}

export class SessionSlices {
	/** A calculation was paused and its end has not been announced. */
	private paused = false;
	private tablesDue = false;
	private readonly waiting: WorkbookChange[] = [];
	/** `EditSession.calculation`. */
	readonly api: SessionCalculation;

	constructor(private readonly host: SliceHost) {
		const { calculator } = host;
		this.api = {
			interactively: (edit) => calculator.interactively(edit),
			progress: () => calculator.progress,
			resume: (timeRemaining) => this.resume(timeRemaining),
			finish: () => this.finish(),
		};
	}

	/** After a calculation: `tables` when data tables follow it. */
	calculated(tables: boolean): void {
		this.tablesDue ||= tables;
		if (this.host.calculator.progress) {
			this.paused = true;
			notePausedCalculation(this.host.workbook, () => this.finish());
			return;
		}
		if (this.paused) notePausedCalculation(this.host.workbook, undefined);
		if (!this.tablesDue) return;
		this.tablesDue = false;
		this.host.settled();
	}

	/** Announces the results of a calculation: now, or once the paused one ends. */
	announce(change: WorkbookChange): void {
		if (!this.host.calculator.progress) {
			this.host.emit(change);
			return;
		}
		this.waiting.push(change);
		// Whoever continues the calculation has to know that one started.
		this.host.emit({ kind: 'view', label: change.label, structural: false, viewOnly: true });
	}

	/** Announces the end of a paused calculation, once. */
	announceEnd(): void {
		if (!this.paused || this.host.calculator.progress) return;
		this.paused = false;
		const changes = this.waiting.splice(0);
		if (!changes.length)
			changes.push({
				kind: 'cells',
				label: 'Calculate now',
				structural: false,
				settledCalculation: true,
			});
		for (const change of changes) this.host.emit(change);
	}

	private resume(timeRemaining?: () => number): boolean {
		const { calculator } = this.host;
		if (!calculator.progress || this.host.busy()) return !calculator.progress;
		calculator.resume(timeRemaining);
		this.calculated(false);
		this.announceEnd();
		return !calculator.progress;
	}

	/** Computes what is left now. */
	finish(): void {
		this.resume();
	}

	/**
	 * Before an edit: finishes the paused calculation unless the edit can join it with the result
	 * it would have had after it. `at` are the cells about to change, whose rows may be re-fitted.
	 */
	beforeEdit(at?: { sheet?: number | undefined; ranges?: readonly CellRange[] | undefined }): void {
		const { calculator, workbook } = this.host;
		if (!calculator.progress) return;
		const sheet = at?.sheet === undefined ? undefined : workbook.sheets[at.sheet];
		const joins =
			calculator.mayMerge() &&
			!workbook.sheets.some((s) => s.dataTables?.length) &&
			!(sheet && at?.ranges?.length && fitsFormulaText(workbook, sheet, at.ranges));
		if (!joins) this.finish();
	}

	/** Before Calculate Now or Calculate Sheet: the paused calculation joins it where it can. */
	beforeCalculation(): void {
		const { calculator } = this.host;
		if (calculator.progress && !calculator.orderFree()) this.finish();
	}

	/** Before a collaborator's change, which may filter, sort or lay out again from results. */
	beforeExternal(): void {
		if (!this.host.calculator.progress) return;
		if (this.host.workbook.sheets.some((s) => s.activeNamedView || s.pivotTables?.length))
			this.finish();
		else this.beforeEdit();
	}

	/** Makes the methods that may read formula results finish a paused calculation first. */
	guard(session: EditSession): void {
		const methods = session as unknown as Record<string, unknown>;
		for (const [name, method] of Object.entries(methods)) {
			if (typeof method !== 'function' || NEEDS_NO_RESULTS.has(name)) continue;
			methods[name] = (...args: unknown[]): unknown => {
				this.finish();
				return Reflect.apply(method, session, args);
			};
		}
	}
}
