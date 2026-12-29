import type { VisioPatternUse } from './model';
import { VisioPackageError } from './package';

/** A pattern takes too much. `shared` when it is the drawing as a whole that has no room left. */
export class PatternLimit extends Error {
	constructor(
		readonly shared = false,
		/** What there was too much of, where it was counted. */
		readonly kind?: keyof PatternBudget,
	) {
		super();
	}
}
/** What the custom patterns of one shape may still take. */
export interface PatternBudget extends Pick<
	VisioPatternUse,
	'work' | 'paints' | 'stops' | 'characters'
> {
	/** Path commands drawn. */
	nodes: number;
	/** The size of the page as SVG, as its export estimates it (`visioShapeSvgBytes`). */
	output: number;
	checkTime: () => void;
	/** Counts memory that is kept; see `keepHeap`. */
	chargeHeap: (bytes: number) => void;
}
export function spend(
	budget: PatternBudget,
	kind: Exclude<keyof PatternBudget, 'checkTime' | 'chargeHeap'>,
	amount: number,
): void {
	if (!(amount <= budget[kind])) throw new PatternLimit(false, kind);
	budget[kind] -= amount;
	if (kind === 'nodes') spend(budget, 'work', amount);
	else budget.checkTime();
}

/**
 * Runs a step that keeps memory. Where the drawing's budget has no room for it, or the step fails,
 * what it charged is given back: a pattern never stops a drawing from opening.
 */
export function keepHeap<T>(
	charge: (bytes: number) => void,
	run: (charge: (bytes: number) => void) => T,
): T {
	let charged = 0;
	try {
		return run((bytes) => {
			charged += bytes;
			charge(bytes);
		});
	} catch (error) {
		charge(-charged);
		if (error instanceof VisioPackageError && error.code === 'LIMIT_XML_MEMORY')
			throw new PatternLimit(true);
		throw error;
	}
}
