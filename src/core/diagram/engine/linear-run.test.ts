/** Figures from the drawings PowerPoint caches for its own layouts in a 650 x 400pt frame. */
import { describe, expect, it } from 'vitest';

import { arrangeComposite } from './alg-composite';
import { arrangeLinear } from './alg-linear';
import type { EngineNode } from './engine-node';
import { evaluateWithReference } from './layout-driver';
import type { LdConstraint, LdRule } from './layout-def-types';
import { runSpan } from './linear-run';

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

function node(name: string, over: Partial<EngineNode> = {}): EngineNode {
	const made: EngineNode = {
		name,
		point: { id: name, type: 'node', children: [] },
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
const FRAME = { x: 0, y: 0, w: 650, h: 400 };

describe('the span of a run', () => {
	it('is the sum of its lengths and spacing', () => {
		expect(runSpan([10, 20, 30], 5)).toEqual({ total: 70, lead: 0 });
		expect(runSpan([], 5)).toEqual({ total: 0, lead: 0 });
	});

	it('reaches the end of an item that a step back leaves behind the last one', () => {
		// "Stacked List": space, list, step back, circle, then the gap to the next.
		const item = [0.4, 0.75, -1.15, 0.5];
		const { total, lead } = runSpan([...item, 0.75, ...item, 0.75, ...item], 0);
		expect(total).toBeCloseTo(3.65);
		expect(lead).toBe(0);
	});

	it('leaves room for an item placed before the first', () => {
		expect(runSpan([10, -30, 5], 0)).toEqual({ total: 30, lead: 20 });
	});
});

describe('arrangeLinear', () => {
	it('gives a composite with an aspect only the box of that aspect', () => {
		const items = [1, 2, 3].map((n) =>
			node(`item${n}`, { alg: { type: 'composite', params: { ar: '0.5' } } }),
		);
		const row = node('row', {
			alg: { type: 'lin', params: {} },
			box: { ...FRAME },
			constraints: [constraint({ refType: 'w' }), constraint({ type: 'h', refType: 'h' })],
			children: items,
		});
		arrangeLinear(row);
		expect(items.map(({ box }) => [box!.w, box!.h])).toEqual([
			[200, 400],
			[200, 400],
			[200, 400],
		]);
		expect(items[0]!.box!.x).toBeCloseTo(25);
	});

	it('shrinks literal steps back with the items when no rule sizes those', () => {
		const names = ['item', 'sp', 'item', 'sp', 'item'];
		const make = (rules: LdRule[]) => {
			const column = node('column', {
				alg: { type: 'lin', params: { linDir: 'fromT' } },
				box: { ...FRAME },
				constraints: [
					constraint({ type: 'h', forName: 'item', refType: 'h' }),
					constraint({ type: 'w', forName: 'item', refType: 'w' }),
					constraint({ type: 'h', forName: 'sp', val: -14.88, hasVal: true }),
				],
				rules,
				children: names.map((name) => node(name, { alg: { type: 'sp', params: {} } })),
			});
			arrangeLinear(column);
			return column.children.map(({ box }) => box!.h);
		};
		const [item, step] = make([]);
		expect(item!).toBeCloseTo(143.4, 0);
		expect(step!).toBeCloseTo(-15.1, 0);
		const rule = { type: 'h', for: 'ch', forName: 'item', ptType: 'all', val: 0 } as LdRule;
		expect(make([rule])[1]!).toBeCloseTo(-42.2, 0);
	});

	it('shrinks only the items a rule lets give way', () => {
		// "Continuous Arrow Process": the arrow keeps the row's width, the columns share what is left.
		const names = ['pad', 'item', 'space', 'item', 'space', 'item', 'back', 'arrow'];
		const row = node('row', {
			alg: { type: 'lin', params: {} },
			box: { ...FRAME },
			constraints: [
				constraint({ forName: 'pad', refType: 'w', fact: 0.08 }),
				constraint({ forName: 'item', refType: 'w' }),
				constraint({
					forName: 'space',
					refType: 'w',
					refFor: 'ch',
					refForName: 'item',
					fact: 0.2,
				}),
				constraint({ forName: 'back', refType: 'w', fact: -1 }),
				constraint({ forName: 'arrow', refType: 'w' }),
			],
			rules: [{ type: 'w', for: 'ch', forName: 'item', ptType: 'all', val: 0 } as LdRule],
			children: names.map((name) => node(name, { alg: { type: 'sp', params: {} } })),
		});
		arrangeLinear(row);
		const width = (name: string) => row.children.find((c) => c.name === name)!.box!.w;
		expect(width('arrow')).toBeCloseTo(650, 0);
		expect(width('pad')).toBeCloseTo(52, 0);
		expect(width('item')).toBeCloseTo((650 - 52) / 3.4, 0);
	});

	it('shares a nested column among rows an ancestor made as tall as the column', () => {
		const rows = [1, 2].map((n) => node(`row${n}`, { values: new Map([['h', 120]]) }));
		const column = node('column', {
			alg: { type: 'lin', params: { linDir: 'fromT' } },
			box: { x: 0, y: 0, w: 100, h: 120 },
			children: rows,
		});
		node('root', { children: [column] });
		arrangeLinear(column);
		expect(rows.map(({ box }) => [box!.y, box!.h])).toEqual([
			[0, 60],
			[60, 60],
		]);
	});
});

describe('arrangeComposite', () => {
	const wide = (parent?: EngineNode) => {
		const child = node('inner', { alg: { type: 'composite', params: {} } });
		const outer = node('outer', {
			alg: { type: 'composite', params: {} },
			box: { ...FRAME },
			constraints: [constraint({ refType: 'h', refFor: 'ch', op: 'gte', fact: 2 })],
			children: [child],
			...(parent ? { parent } : {}),
		});
		arrangeComposite(outer);
		return child.box!;
	};

	it('lays a whole diagram out smaller when it asks for more than its frame', () => {
		// "Circular Picture Callout": at least twice as wide as tall.
		const box = wide();
		expect(box.w).toBeCloseTo(650, 0);
		expect(box.h).toBeCloseTo(325, 0);
		expect(box.y).toBeCloseTo(37.5, 0);
	});

	it('leaves a nested one to its parent', () => {
		expect(wide(node('parent')).w).toBeCloseTo(800);
	});

	it('reads a size with only an upper bound as that bound', () => {
		// "Horizontal Action List": `h` without a value beside `h lte 0.3 x w`.
		const title = node('title', {
			constraints: [
				constraint({ type: 'h', for: 'self', refType: 'w', op: 'lte', fact: 0.3 }),
				constraint({ type: 'h', for: 'self' }),
			],
		});
		const body = node('body');
		const card = node('card', {
			alg: { type: 'composite', params: { horzAlign: 'none', vertAlign: 'none' } },
			box: { x: 0, y: 0, w: 210, h: 380 },
			constraints: [
				constraint({ forName: 'title', refType: 'w' }),
				constraint({ type: 't', forName: 'title' }),
				constraint({ type: 't', forName: 'body', refType: 'h', refFor: 'ch', refForName: 'title' }),
			],
			children: [title, body],
		});
		node('list', { children: [card] });
		// The driver reads a node's constraints against its box before it arranges the children.
		evaluateWithReference(card, 210, 380);
		arrangeComposite(card);
		expect(title.box!.h).toBeCloseTo(63);
		expect(body.box!.y).toBeCloseTo(63);
	});
});
