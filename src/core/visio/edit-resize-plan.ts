import { attribute, children } from './sheet';
import { fail } from './package-common';
import type { VisioFormulaWrite } from './edit-formula-writer';

export interface VisioResizeWrite {
	/** Omitted for the top-level resize target. */
	shape?: Element;
	name: string;
	value: number;
	formula?: string;
	/** A formula that takes the value itself: written by its plan, in the cell the plan names. */
	planned?: VisioFormulaWrite | undefined;
}

/** Reject ambiguous spelling before trusting a transform or its protection caches. */
export function assertCanonicalResizeCells(shape: Element): void {
	const canonical = [
		'Width',
		'Height',
		'PinX',
		'PinY',
		'LocPinX',
		'LocPinY',
		'Angle',
		'FlipX',
		'FlipY',
		'LockMoveX',
		'LockMoveY',
		'LockWidth',
		'LockHeight',
		'LockAspect',
		'LockDelete',
		'ResizeMode',
	];
	for (const cell of children(shape, 'Cell')) {
		const name = attribute(cell, 'N') ?? '';
		if (
			canonical.some(
				(expected) => expected.toLowerCase() === name.toLowerCase() && expected !== name,
			)
		)
			fail(
				'EDIT_AMBIGUOUS_CELL',
				'Noncanonical transform and protection cell names are unsupported.',
			);
	}
}
