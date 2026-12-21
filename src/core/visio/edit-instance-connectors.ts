import { connectRows } from './edit-connector';
import { isNativeGlueCell, visioPointGlueTarget } from './edit-connector-glue';
import type { InstanceScope } from './edit-instance-scope';
import {
	effectiveFormula,
	effectiveNode,
	type InstanceCell,
	type InstanceSheet,
} from './edit-instance-sheet';
import { visioFormulaCachedValue } from './formula';
import { fail } from './package-common';
import { attribute } from './sheet';

/** One glued end of a line inside a group instance, and the member it is glued to. */
interface InternalEnd {
	line: InstanceSheet;
	target: InstanceSheet;
	end: 'Begin' | 'End';
}

/**
 * The lines of a group instance that are glued only to other members of it. They are drawn in the
 * group's own coordinates, so they stay in place when the group is moved, turned or flipped.
 */
export function internalConnectors(
	root: Element,
	scope: InstanceScope,
): { ids: ReadonlySet<string>; ends: readonly InternalEnd[] } {
	const members = new Map(
		scope.sheets.slice(1).map((sheet) => [attribute(sheet.instance, 'ID') ?? '', sheet]),
	);
	const ids = new Set<string>();
	const outside = new Set<string>();
	const ends: InternalEnd[] = [];
	for (const row of members.size ? connectRows(root) : []) {
		const from = attribute(row, 'FromSheet') ?? '';
		const line = members.get(from);
		if (!line) continue;
		const target = members.get(attribute(row, 'ToSheet') ?? '');
		const end = /^(Begin|End)X$/.exec(attribute(row, 'FromCell') ?? '')?.[1];
		if (!target || !end) {
			outside.add(from);
			continue;
		}
		ids.add(from);
		ends.push({ line, target, end: end as 'Begin' | 'End' });
	}
	for (const id of outside) ids.delete(id);
	return { ids, ends: ends.filter(({ line }) => ids.has(attribute(line.instance, 'ID') ?? '')) };
}

const value = (cell: InstanceCell | undefined, fallback?: number): number => {
	const node = cell && effectiveNode(cell);
	if (!node && fallback !== undefined) return fallback;
	try {
		if (!node || node.hasAttribute('E')) throw new Error('no value');
		return visioFormulaCachedValue(attribute(node, 'V') ?? '', attribute(node, 'U')).value;
	} catch {
		return fail('UNSUPPORTED_INSTANCE_EDIT', 'A line in the stencil shape has no usable ends.');
	}
};

/**
 * Where the glued ends lie after the group is resized. An end that walks to a side of an upright
 * member keeps its place on that side, so it scales with the member. An end at a connection point,
 * at a turned member or deeper in the group, and a path stored as plain numbers, do not simply
 * scale: the resize is refused rather than leaving the line beside its shape.
 */
export function scaleInternalEnds(
	scope: InstanceScope,
	ends: readonly InternalEnd[],
	across: number,
	up: number,
): Map<InstanceCell, number> {
	const result = new Map<InstanceCell, number>();
	const refuse = () =>
		fail(
			'UNSUPPORTED_INSTANCE_EDIT',
			'The stencil shape holds a glued line that cannot follow a new size.',
		);
	const nested = (sheet: InstanceSheet) =>
		sheet.instance.parentNode?.parentNode !== scope.root.instance;
	for (const { line, target, end } of ends) {
		if (nested(line) || nested(target) || value(target.byName.get('angle'), 0) !== 0) refuse();
		for (const cell of line.cells)
			if (
				/^geometry\d+\.[xy]\d+$/.test(cell.names[0] ?? '') &&
				!cell.relative &&
				!effectiveFormula(cell) &&
				value(cell, 0) !== 0
			)
				refuse();
		for (const axis of ['X', 'Y'] as const) {
			const name = `${end}${axis}`;
			const cell = line.byName.get(name.toLowerCase());
			const formula = cell && effectiveFormula(cell);
			if (!cell || !formula || !isNativeGlueCell(name, formula) || visioPointGlueTarget(formula))
				return refuse();
			result.set(cell, value(cell) * (axis === 'X' ? across : up));
		}
	}
	return result;
}
