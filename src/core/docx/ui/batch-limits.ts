import type { Step } from 'prosemirror-transform';

/** The most steps in a batch, and the most characters of their JSON. */
export const MAX_STEPS = 500;
export const MAX_LENGTH = 1_000_000;

/** As many of `steps`, from the first on, as one batch can hold: the rest is for the next one. */
export function batchOf(steps: readonly Step[]): unknown[] {
	let left = MAX_LENGTH - 2;
	return steps
		.slice(0, MAX_STEPS)
		.map((step) => step.toJSON() as unknown)
		.filter((step, index) => (left -= JSON.stringify(step).length + 1) >= 0 || !index);
}
