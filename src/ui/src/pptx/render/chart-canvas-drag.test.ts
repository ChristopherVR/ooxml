// @vitest-environment happy-dom
import { describe, expect, it } from 'vitest';

import { applyChartPartHighlight, CHART_PART_SELECTED_CLASS } from './chart-canvas-drag';
import { chartPartToAttrs } from './chart-interaction';
import type { ChartPartRef } from './chart-view-model';

const part = (seriesIndex: number, seriesIdx?: number): ChartPartRef => ({
	role: 'dataPoint',
	seriesIndex,
	pointIndex: 0,
	...(seriesIdx === undefined ? {} : { seriesIdx }),
});

function draw(...parts: ChartPartRef[]) {
	const root = document.createElement('div');
	const marks = parts.map((drawn) => {
		const node = document.createElement('i');
		for (const [name, value] of Object.entries(chartPartToAttrs(drawn)))
			node.setAttribute(name, value);
		root.append(node);
		return node;
	});
	const lit = () => marks.map((node) => node.classList.contains(CHART_PART_SELECTED_CLASS));
	return { root, lit };
}

describe('applyChartPartHighlight', () => {
	it('lights the mark of the picked series in a picture drawn before it moved', () => {
		const { root, lit } = draw(part(0, 4), part(1, 5));
		applyChartPartHighlight(root, part(0, 5));
		expect(lit()).toEqual([false, true]);
		applyChartPartHighlight(root, part(0, 6));
		expect(lit()).toEqual([false, false]);
	});

	it('goes by position where series share an index, or have none', () => {
		const shared = draw(part(0, 4), part(1, 4));
		applyChartPartHighlight(shared.root, part(1, 4));
		expect(shared.lit()).toEqual([false, true]);
		const plain = draw(part(0), part(1));
		applyChartPartHighlight(plain.root, part(1));
		expect(plain.lit()).toEqual([false, true]);
		applyChartPartHighlight(plain.root, null);
		expect(plain.lit()).toEqual([false, false]);
	});
});
