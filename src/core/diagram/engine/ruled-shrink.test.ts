import { describe, expect, it } from 'vitest';

import { hasLiteral, hasSelfMaximum, setsChild } from './declared-constraints';
import type { EngineNode } from './engine-node';
import { evaluateWithReference } from './layout-driver';
import type { LdConstraint, LdRule } from './layout-def-types';
import { ruledNames } from './ruled-shrink';

function constraint(over: Partial<LdConstraint>): LdConstraint {
	return {
		type: 'w',
		for: 'ch',
		ptType: 'all',
		refType: 'none',
		refFor: 'self',
		refPtType: 'all',
		op: 'none',
		val: 0,
		hasVal: false,
		fact: 1,
		...over,
	};
}
const rule = (forName: string, over: Partial<LdRule> = {}): LdRule => ({
	type: 'w',
	for: 'ch',
	forName,
	ptType: 'all',
	val: 0,
	fact: Number.NaN,
	max: Number.NaN,
	...over,
});

function node(name: string, over: Partial<EngineNode> = {}, pointType = 'node'): EngineNode {
	const made: EngineNode = {
		name,
		point: { id: name, type: pointType, children: [] } as EngineNode['point'],
		alg: { type: 'tx', params: {} },
		presOf: [],
		hasPresOf: false,
		presOfAnchored: false,
		constraints: [],
		rules: [],
		vars: {},
		children: [],
		order: 0,
		values: new Map(),
		minValues: new Map(),
		maxValues: new Map(),
		deferred: [],
		groups: [],
		rotation: 0,
		...over,
	};
	for (const child of made.children) child.parent = made;
	return made;
}

/** The widths of the children of a 600 wide node whose ruled children shrink to a half. */
function halved(
	constraints: LdConstraint[],
	children: EngineNode[],
	rules = children.map(({ name }) => rule(name)),
): Array<number | undefined> {
	const run = node('run', { constraints, rules, children });
	evaluateWithReference(run, 600, 400, { type: 'w', scale: 0.5 });
	return children.map((child) => child.values.get('w'));
}
const ofRun = constraint({ forName: 'a', refType: 'w' });

describe('shrinking the ruled children of a run', () => {
	it('scales a child sized by another ruled one once, in either order', () => {
		const ofFirst = constraint({
			forName: 'b',
			refType: 'w',
			refFor: 'ch',
			refForName: 'a',
			fact: 0.5,
		});
		expect(halved([ofRun, ofFirst], [node('a'), node('b')])).toEqual([300, 150]);
		expect(halved([ofFirst, ofRun], [node('a'), node('b')])).toEqual([300, 150]);
	});

	it('follows the length through another type', () => {
		const chain = [
			ofRun,
			constraint({ type: 'h', forName: 'a', refType: 'w', refFor: 'ch', refForName: 'a', fact: 2 }),
			constraint({ forName: 'b', refType: 'h', refFor: 'ch', refForName: 'a' }),
		];
		expect(halved(chain, [node('a'), node('b')])).toEqual([300, 600]);
	});

	it('leaves a ruled child alone when a constraint sizes the transitions between them', () => {
		// "Accent Process": arrows a third as wide as the ruled columns, named by point type only.
		const arrows = constraint({
			ptType: 'sibTrans',
			refType: 'w',
			refFor: 'ch',
			refForName: 'a',
			fact: 1 / 3,
		});
		const [column, arrow] = halved(
			[ofRun, arrows],
			[node('a'), node('', {}, 'sibTrans')],
			[rule('a')],
		);
		expect(column).toBe(300);
		expect(arrow).toBeCloseTo(100, 6);
	});

	it('does not shrink an old value again when its reference is missing', () => {
		const missing = constraint({ forName: 'a', refType: 'w', refFor: 'ch', refForName: 'gone' });
		expect(halved([ofRun, missing], [node('a')])).toEqual([300]);
	});
});

describe('what a node declares', () => {
	it('names the children its finite rules reach, per direction', () => {
		const run = node('run', {
			rules: [
				rule('a'),
				rule('b', { val: Number.POSITIVE_INFINITY }),
				rule('c', { type: 'h' }),
				rule('d', { for: 'des' }),
			],
		});
		expect([...ruledNames(run, 'w')!]).toEqual(['a']);
		expect([...ruledNames(run, 'h')!]).toEqual(['c']);
		expect(ruledNames(node('plain'), 'w')).toBeUndefined();
	});

	it('answers from one reading of the list, and reads a longer one again', () => {
		const run = node('run', {
			constraints: [
				constraint({ forName: 'a', val: 10, hasVal: true }),
				constraint({ forName: 'b' }),
				constraint({ type: 'h', for: 'self', op: 'lte', refType: 'w' }),
			],
		});
		expect([setsChild(run, 'a', 'w'), setsChild(run, 'b', 'w'), setsChild(run, 'a', 'h')]).toEqual([
			true,
			false,
			false,
		]);
		expect([hasSelfMaximum(run, 'h'), hasSelfMaximum(run, 'w')]).toEqual([true, false]);
		expect(hasLiteral(run, constraint({ type: 'ctrX', forName: 'a' }), 'w')).toBe(true);
		expect(hasLiteral(run, constraint({ type: 'ctrX', forName: 'b' }), 'w')).toBe(false);
		run.constraints.push(constraint({ forName: 'b', refType: 'w' }));
		expect(setsChild(run, 'b', 'w')).toBe(true);
	});
});
