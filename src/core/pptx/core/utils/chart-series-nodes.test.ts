import { describe, expect, it } from 'vitest';

import type { XmlObject } from '../types';
import { alignChartSeriesNodes } from './chart-series-nodes';

const localName = (key: string) => key.replace(/^.*:/u, '');
const ser = (idx: number | undefined, name: string): XmlObject => ({
	...(idx === undefined ? {} : { 'c:idx': { '@_val': String(idx) } }),
	name,
});
const names = (container: unknown) =>
	[(container as XmlObject)['c:ser'] ?? []].flat().map((node) => (node as XmlObject).name);

describe('alignChartSeriesNodes', () => {
	const plotArea = (): XmlObject => ({
		'c:layout': '',
		'c:barChart': { 'c:ser': [ser(0, 'A'), ser(2, 'C')] },
		'c:lineChart': { 'c:ser': ser(1, 'B') },
	});

	it('pairs data listed across groups with the nodes by index', () => {
		const tree = plotArea();
		expect(alignChartSeriesNodes(tree, [0, 1, 2], localName)).toEqual([0, 2, 1]);
		expect(tree).toEqual(plotArea());
	});

	it('orders the nodes of a group as the data lists them', () => {
		const tree = plotArea();
		expect(alignChartSeriesNodes(tree, [2, 1, 0], localName)).toEqual([0, 2, 1]);
		expect(names(tree['c:barChart'])).toEqual(['C', 'A']);
	});

	it('drops the node of a series the data no longer has, and puts new series last', () => {
		const tree = plotArea();
		expect(alignChartSeriesNodes(tree, [undefined, 2], localName)).toEqual([1, 0]);
		expect(names(tree['c:barChart'])).toEqual(['C']);
		expect(names(tree['c:lineChart'])).toEqual([]);
	});

	it('leaves a part alone whose indexes repeat or are missing', () => {
		for (const last of [ser(0, 'B'), ser(undefined, 'B')]) {
			const tree = { ...plotArea(), 'c:lineChart': { 'c:ser': last } };
			const before = structuredClone(tree);
			expect(alignChartSeriesNodes(tree, [2, 0], localName)).toBeUndefined();
			expect(tree).toEqual(before);
		}
	});
});
