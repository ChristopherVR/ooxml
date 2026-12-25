// Moves the places an undo step names past the rows and columns that others inserted or deleted.
import { MAX_COL, MAX_ROW, type CellRange } from '../address';
import { renameSheetInFormula, shiftFormula } from '../edit/deps';
import { type AxisShift, shiftIndex, shiftRange } from '../edit/range-math';
import type { UnclearLines } from './live-shifts';

export interface SheetShift {
	/** The sheet's index before the version was adopted. */
	readonly sheet: number;
	readonly shift: AxisShift;
}

/** Lines of a sheet that may be elsewhere than its shifts say. */
export interface SheetUnclear {
	readonly sheet: number;
	readonly lines: UnclearLines;
}

export interface SheetRename {
	readonly from: string;
	readonly to: string;
}

export const inverse = (shift: AxisShift): AxisShift => ({ ...shift, count: -shift.count });

/** The whole lines a shift inserts. */
export function insertedLines({ axis, at, count }: AxisShift): CellRange {
	const last = at + count - 1;
	return axis === 'row'
		? { start: { row: at, col: 0 }, end: { row: last, col: MAX_COL } }
		: { start: { row: 0, col: at }, end: { row: MAX_ROW, col: last } };
}

/**
 * The coordinates of one undo step. The user's own later insertions (`own`, the latest first) lie
 * between its state and the one on screen, so a place goes up through them, past what others did,
 * and down again through the same insertions as they are now.
 */
export class StepFrame {
	readonly #own: { before: SheetShift; after: AxisShift }[] = [];

	constructor(
		readonly remote: readonly SheetShift[],
		readonly names: readonly string[],
		readonly renames: readonly SheetRename[],
		readonly unclear: readonly SheetUnclear[] = [],
	) {}

	/** Everything below this step in the stack was before this insertion. */
	push(before: SheetShift, after: AxisShift): void {
		this.#own.push({ before, after });
	}

	/** From this step to the state others changed. */
	#mine(sheet: number): AxisShift[] {
		return this.#own
			.filter(({ before }) => before.sheet === sheet)
			.map(({ before }) => before.shift)
			.reverse();
	}

	#up(sheet: number): AxisShift[] {
		const theirs = this.remote.filter((entry) => entry.sheet === sheet);
		return [...this.#mine(sheet), ...theirs.map(({ shift }) => shift)];
	}

	#down(sheet: number): AxisShift[] {
		return this.#own
			.filter(({ before }) => before.sheet === sheet)
			.map(({ after }) => inverse(after));
	}

	/** Whether places on `sheet` move at all. */
	moves(sheet: number): boolean {
		return this.remote.some((entry) => entry.sheet === sheet);
	}

	/** Whether it is not certain where all of `range` went when others moved lines. */
	isUnclear(sheet: number, range: CellRange): boolean {
		const near = this.unclear.filter((entry) => entry.sheet === sheet);
		if (!near.length) return false;
		let own: CellRange | undefined = range;
		for (const shift of this.#mine(sheet)) own = own && shiftRange(own, shift);
		return near.some(
			({ lines: { axis, first, last } }) =>
				!!own && own.start[axis] <= last && own.end[axis] >= first,
		);
	}

	/** The range as it is on screen now; undefined when others deleted all of it. */
	shown(sheet: number, range: CellRange): CellRange | undefined {
		let out: CellRange | undefined = range;
		for (const shift of this.#up(sheet)) out = out && shiftRange(out, shift);
		return out;
	}

	/** Takes a range `shown` gave back to the step's own state. */
	stored(sheet: number, range: CellRange): CellRange | undefined {
		let out: CellRange | undefined = range;
		for (const shift of this.#down(sheet)) out = out && shiftRange(out, shift);
		return out;
	}

	/** Maps rows and columns of `sheet`; an index is undefined when its line is gone. */
	mapper(sheet: number): (axis: 'row' | 'col', index: number) => number | undefined {
		const shifts = [...this.#up(sheet), ...this.#down(sheet)];
		const known = { row: new Map<number, number | undefined>(), col: new Map() };
		return (axis, index) => {
			const cache: Map<number, number | undefined> = known[axis];
			if (cache.has(index)) return cache.get(index);
			let out: number | undefined = index;
			for (const shift of shifts)
				if (shift.axis === axis && out !== undefined) out = shiftIndex(out, shift);
			cache.set(index, out);
			return out;
		};
	}

	/** A formula of the step as it reads after what others did. */
	formula(formula: string, sheet: number): string {
		if (!this.remote.length && !this.renames.length) return formula;
		const own = this.names[sheet] ?? '';
		let out = formula;
		const apply = (index: number, shift: AxisShift) => {
			out = shiftFormula(out, own, { sheet: this.names[index] ?? '', ...shift });
		};
		for (const { before } of [...this.#own].reverse()) apply(before.sheet, before.shift);
		for (const { sheet: index, shift } of this.remote) apply(index, shift);
		for (const { before, after } of this.#own) apply(before.sheet, inverse(after));
		for (const { from, to } of this.renames) out = renameSheetInFormula(out, from, to);
		return out;
	}
}
