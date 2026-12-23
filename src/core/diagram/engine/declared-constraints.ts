/**
 * What a node's constraint list says as a whole. Several rules of the engine depend on another
 * entry of the same list ("is there a font size that assigns this length too?"). Definitions come
 * from files, so the list is read once per node instead of once per constraint.
 */
import { FONT_TYPES } from './constraint-units';
import type { EngineNode } from './engine-node';
import type { LdConstraint } from './layout-def-types';

type Target = Pick<LdConstraint, 'type' | 'for' | 'forName'>;

interface DeclaredFacts {
	/** The list's length when it was read; a list that grew since is read again. */
	length: number;
	/** The targets whose value a font size assigns. */
	fontAssigned: Set<string>;
	/** The targets, with their point type, that have a literal value. */
	literals: Set<string>;
	/** The types the node bounds above on itself. */
	selfMaxima: Set<string>;
	/** The child names and types the list gives a value. */
	childValues: Set<string>;
}

const factsOf = new WeakMap<readonly LdConstraint[], DeclaredFacts>();

const key = (...parts: Array<string | undefined>): string =>
	parts.map((part) => part ?? '').join('\n');
const target = ({ type, for: relation, forName }: Target): string => key(type, relation, forName);

function declaredFacts({ constraints }: EngineNode): DeclaredFacts {
	const known = factsOf.get(constraints);
	if (known && known.length === constraints.length) return known;
	const facts: DeclaredFacts = {
		length: constraints.length,
		fontAssigned: new Set(),
		literals: new Set(),
		selfMaxima: new Set(),
		childValues: new Set(),
	};
	for (const entry of constraints) {
		const assigns = entry.op === 'none' || entry.op === 'equ';
		const literal = entry.refType === 'none' && entry.hasVal;
		if (assigns && FONT_TYPES.has(entry.refType)) facts.fontAssigned.add(target(entry));
		if (literal) facts.literals.add(key(target(entry), entry.ptType));
		if (entry.for === 'self' && entry.op === 'lte') facts.selfMaxima.add(entry.type);
		if (entry.for === 'ch' && entry.forName && assigns && (literal || entry.refType !== 'none'))
			facts.childValues.add(key(entry.type, entry.forName));
	}
	factsOf.set(constraints, facts);
	return facts;
}

/** Whether `node` also sets what `constraint` addresses from a font size. */
export const hasFontAssignment = (node: EngineNode, constraint: Target): boolean =>
	declaredFacts(node).fontAssigned.has(target(constraint));

/** Whether `node` gives the target of `constraint` a literal `type`. */
export const hasLiteral = (node: EngineNode, constraint: LdConstraint, type: string): boolean =>
	declaredFacts(node).literals.has(key(target({ ...constraint, type }), constraint.ptType));

/** Whether `node` declares an upper bound of `type` on itself. */
export const hasSelfMaximum = (node: EngineNode, type: string): boolean =>
	declaredFacts(node).selfMaxima.has(type);

/** Whether `node` gives its children called `name` a value of `type`. */
export const setsChild = (node: EngineNode, name: string, type: string): boolean =>
	declaredFacts(node).childValues.has(key(type, name));
