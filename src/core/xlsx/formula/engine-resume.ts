// A recalculation that can stop between two formulas and go on later, so an editor stays usable
// while a slow workbook calculates. `EngineCore.steps` does the work and yields where it may pause;
// this keeps the paused work, continues it, and turns it into plain dirty formulas when another
// change arrives first, so nothing it had not reached is ever forgotten.
import { cellKey } from '../address';
import { EngineCore } from './engine-core';
import type { CalculationProgress } from './engine-types';
import { CIRCULAR_REFERENCE_WARNING } from './engine-types';
import type { FormulaNode } from './graph';
import { CalculationStopped } from './recalc-limits';
import { isSpillFree } from './spill-free';

export abstract class EngineResume extends EngineCore {
	/** The paused recalculation, or the one running now. */
	private work: Generator<void, void> | undefined;
	/** Formulas a paused recalculation had not computed when another change took over. */
	private owed = new Set<FormulaNode>();
	/** How many formulas the paused recalculation began with, for its progress. */
	private total = 0;
	/** The time a slice has left, while a sliced recalculation may start (see `sliced`). */
	private slice: (() => number) | undefined;

	/** Records why a recalculation stopped before its end (defined by the engine). */
	protected abstract stoppedBy(reason: CalculationStopped['reason']): void;

	/** What is left of a paused recalculation, or undefined when there is none. */
	get calculating(): CalculationProgress | undefined {
		if (!this.queued) return undefined;
		const remaining = this.queued.size;
		return { remaining, total: Math.max(this.total, remaining) };
	}

	/** Runs `recalculate`, which may leave its recalculation paused when the time is up. */
	sliced(timeRemaining: () => number, recalculate: () => void): boolean {
		const outer = this.slice;
		this.slice = timeRemaining;
		try {
			recalculate();
		} finally {
			this.slice = outer;
		}
		return !this.queued;
	}

	/** Continues a paused recalculation until the time is up, or to its end. True when finished. */
	resume(timeRemaining?: () => number): boolean {
		if (!this.queued) return true;
		// What was cached between the slices described values this one may change.
		this.valueGeneration++;
		this.proceed(timeRemaining);
		return !this.queued;
	}

	/** Starts a recalculation of `seeds`, their dependents and everything an earlier one owes. */
	protected run(seeds: Set<FormulaNode>, everything: boolean): void {
		const owed = this.takeOwed();
		this.total = 0;
		this.work = this.steps(seeds, everything, owed);
		this.proceed(this.slice);
	}

	private proceed(timeRemaining: (() => number) | undefined): void {
		const { work } = this;
		if (!work) return;
		this.limits.beginSlice(timeRemaining);
		let finished = true;
		try {
			finished = work.next().done === true;
			if (finished) this.reportCycles();
			else {
				this.limits.paused();
				this.total = Math.max(this.total, this.queued?.size ?? 0);
			}
		} catch (e) {
			if (!(e instanceof CalculationStopped)) throw e;
			this.stoppedBy(e.reason);
		} finally {
			this.limits.beginSlice(undefined);
			if (finished) {
				this.work = undefined;
				this.queued = undefined;
			}
		}
	}

	private reportCycles(): void {
		const { warnings } = this.workbook;
		if (this.cycles.size && !warnings.includes(CIRCULAR_REFERENCE_WARNING))
			warnings.push(CIRCULAR_REFERENCE_WARNING);
	}

	/** Whether formulas a structural edit or an earlier recalculation left are still to compute. */
	protected get owes(): boolean {
		return this.owed.size > 0;
	}

	/**
	 * Whether the paused recalculation may take in another change and still end as if it had
	 * finished first: not when the order shows in the result, as it does while circular references
	 * iterate (they start from the values of the last calculation) and where spills can collide.
	 */
	mergeable(): boolean {
		if (!this.queued) return true;
		if (this.workbook.iterate) return false;
		for (const node of this.unsettled()) if (!isSpillFree(node)) return false;
		return true;
	}

	/** The formulas the paused recalculation has yet to compute or to compute again. */
	private unsettled(): Set<FormulaNode> {
		const out = new Set(this.queued);
		if (this.footprintChanges.length)
			for (const node of this.closure(this.readersOfMovedSpills())) out.add(node);
		return out;
	}

	/** Ends the paused recalculation; the next one computes what it had not reached. */
	protected oweQueue(): void {
		if (!this.queued) return;
		for (const node of this.unsettled()) this.owed.add(node);
		this.dropQueue();
	}

	/** Before a change of cells: what is owed joins it, or is computed first where order shows. */
	protected absorbQueue(): void {
		if (this.mergeable()) this.oweQueue();
		else this.resume();
	}

	/** Forgets the paused recalculation: everything is about to be recalculated. */
	protected forgetQueue(): void {
		this.owed.clear();
		this.dropQueue();
	}

	private dropQueue(): void {
		const { work } = this;
		this.work = undefined;
		this.queued = undefined;
		work?.return();
	}

	/** Takes the owed formulas that are still in the graph. */
	private takeOwed(): Set<FormulaNode> {
		const { owed } = this;
		if (!owed.size) return owed;
		this.owed = new Set();
		for (const node of owed)
			if (this.nodes.get(node.sheet)?.get(cellKey(node.row, node.col)) !== node) owed.delete(node);
		return owed;
	}
}
