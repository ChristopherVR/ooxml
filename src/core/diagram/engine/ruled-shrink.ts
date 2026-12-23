/**
 * Shrinking a run by its rules (ECMA-376 Part 1, 21.4.2.24): a `dgm:rule` for a named child lets
 * that child give way along the run, and only the ruled children shrink.
 */
import { relatedNodes } from './constraint-eval';
import { FONT_TYPES } from './constraint-units';
import type { EngineNode } from './engine-node';
import type { LdConstraint, LdRule } from './layout-def-types';

/** Only the children a rule lets give way along `type`, at `scale` of their declared length. */
export interface RuledShrink {
	type: 'w' | 'h';
	scale: number;
}

type RuledNames = Record<RuledShrink['type'], Set<string>>;
const namesOf = new WeakMap<readonly LdRule[], RuledNames & { length: number }>();

/**
 * The names of the children `node`'s rules let give way along `type`; `undefined` without such a
 * rule, when everything along the run shrinks together. "Continuous Arrow Process" has one for its
 * text columns, so the arrow behind them keeps the whole width.
 */
export function ruledNames(
	{ rules }: EngineNode,
	type: RuledShrink['type'],
): ReadonlySet<string> | undefined {
	let names = namesOf.get(rules);
	if (!names || names.length !== rules.length) {
		names = { length: rules.length, w: new Set(), h: new Set() };
		for (const rule of rules)
			if (
				(rule.type === 'w' || rule.type === 'h') &&
				rule.for === 'ch' &&
				rule.forName &&
				Number.isFinite(rule.val)
			)
				names[rule.type].add(rule.forName);
		namesOf.set(rules, names);
	}
	return names[type].size > 0 ? names[type] : undefined;
}

/**
 * Scales the ruled children of `node` as its constraints size them: call the result with each
 * constraint that has just given its targets a value. A length taken from one that is scaled
 * already ("Accent Process"'s arrows, a third of a ruled column) is not scaled again.
 */
export function ruledShrinker(
	node: EngineNode,
	{ type, scale }: RuledShrink,
): (constraint: LdConstraint) => void {
	const names = ruledNames(node, type);
	const scaled = new Map<EngineNode, Set<string>>();
	return (constraint) => {
		if (constraint.op !== 'none' && constraint.op !== 'equ') return;
		// Only assigned during a font search; scaling it otherwise would shrink an old value again.
		if (FONT_TYPES.has(constraint.refType)) return;
		const { refType, refFor, refForName, refPtType } = constraint;
		const source =
			refFor === 'self' && !refForName
				? node
				: relatedNodes(node, refFor, refForName, refPtType)[0];
		const inherited =
			refType !== 'none' && source !== undefined && scaled.get(source)?.has(refType) === true;
		const targets = relatedNodes(node, constraint.for, constraint.forName, constraint.ptType);
		for (const target of targets) {
			const gives =
				!inherited &&
				constraint.type === type &&
				constraint.for === 'ch' &&
				names?.has(target.name) === true;
			const value = gives ? target.values.get(type) : undefined;
			if (value !== undefined) target.values.set(type, value * scale);
			if (inherited || value !== undefined) {
				const types = scaled.get(target) ?? new Set<string>();
				scaled.set(target, types.add(constraint.type));
			} else {
				scaled.get(target)?.delete(constraint.type);
			}
		}
	};
}
