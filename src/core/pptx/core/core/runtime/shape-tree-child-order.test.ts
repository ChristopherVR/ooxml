import { describe, expect, it } from 'vitest';

import { childMarkup, completeChildOrder } from './shape-tree-child-order';

const child = (tag: string, indexInType: number) => ({ tag, indexInType });

describe('completeChildOrder', () => {
	it('numbers the children of each tag in document order', () => {
		expect(
			completeChildOrder(
				[
					{ tag: 'p:sp', start: 5 },
					{ tag: 'p:grpSp', start: 10 },
					{ tag: 'p:sp', start: 40 },
				],
				[child('p:sp', 0), child('p:sp', 1), child('p:grpSp', 0)],
			),
		).toStrictEqual([
			{ tag: 'p:sp', indexInType: 0, start: 5 },
			{ tag: 'p:grpSp', indexInType: 0, start: 10 },
			{ tag: 'p:sp', indexInType: 1, start: 40 },
		]);
	});

	it('finds the children of an envelope behind the plain ones, at their place', () => {
		// `unwrapAlternateContent` appends them, so the parsed list is [first, last, enveloped].
		expect(
			completeChildOrder(
				[
					{ tag: 'p:sp', start: 5 },
					{ tag: 'p:sp', start: 10, alternate: true },
					{ tag: 'p:sp', start: 40 },
				],
				[child('p:sp', 0), child('p:sp', 1), child('p:sp', 2)],
			).map(({ indexInType }) => indexInType),
		).toStrictEqual([0, 2, 1]);
	});

	it('keeps every parsed child the scan did not find', () => {
		expect(
			completeChildOrder([{ tag: 'p:sp', start: 5 }], [child('p:sp', 0), child('p:pic', 0)]),
		).toStrictEqual([{ tag: 'p:sp', indexInType: 0, start: 5 }, child('p:pic', 0)]);
	});
});

describe('childMarkup', () => {
	it('starts at the start tag, and is unknown for a child without one', () => {
		expect(childMarkup('<a/><b/>', { start: 4 })).toBe('<b/>');
		expect(childMarkup('<a/><b/>', {})).toBeUndefined();
		expect(childMarkup(undefined, { start: 4 })).toBeUndefined();
	});
});
