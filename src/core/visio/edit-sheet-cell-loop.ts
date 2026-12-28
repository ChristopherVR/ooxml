import type { InstanceScope } from './edit-instance-scope';
import { effectiveFormula, type InstanceCell } from './edit-instance-sheet';
import { fail } from './package-common';
import { attribute } from './sheet';

const MAX_VISITED = 20_000;

/** Names a formula mentions, those inside its quoted text included. */
const mentioned = (source: string): { cell: string; shapeId?: string }[] =>
	[...source.matchAll(/(?:\bSheet\.(\d+)!)?([A-Za-z_][A-Za-z_0-9.]*)/g)].map((match) => ({
		cell: match[2]!,
		...(match[1] === undefined ? {} : { shapeId: match[1] }),
	}));

/** Refuse `source` in `target` when a cell it reads already follows `target`, or is `target`. */
export function assertNoLoop(scope: InstanceScope, target: InstanceCell, source: string): void {
	const seen = new Set<InstanceCell>();
	const read = (from: InstanceCell, formula: string, local: boolean) => {
		for (const { cell, shapeId } of mentioned(formula)) {
			const input = scope.resolve(from, cell, shapeId, local);
			if (input) seen.add(input);
		}
	};
	read(target, source, true);
	// A set visits what is added to it while it is walked.
	for (const cell of seen) {
		if (cell === target) fail('INVALID_FORMULA', 'The formula would read its own cell.');
		if (seen.size > MAX_VISITED)
			fail('LIMIT_FORMULA_STEPS', 'ShapeSheet dependency evaluation limit exceeded.');
		const formula = effectiveFormula(cell);
		const own = attribute(cell.local, 'F');
		if (formula) read(cell, formula, own !== undefined && own !== 'Inh');
	}
}
