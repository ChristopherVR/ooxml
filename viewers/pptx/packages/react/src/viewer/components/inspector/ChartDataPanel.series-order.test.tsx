// @vitest-environment happy-dom
import type { ChartPptxElement, PptxChartData } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { ChartDataPanel } from './ChartDataPanel';

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => root.unmount());
	container.remove();
});

const chart = (): ChartPptxElement =>
	({
		id: 'c1',
		type: 'chart',
		x: 0,
		y: 0,
		width: 400,
		height: 300,
		chartData: {
			chartType: 'line',
			categories: ['Q1'],
			series: ['A', 'B', 'C'].map((name, idx) => ({ name, values: [idx], idx })),
		},
	}) as ChartPptxElement;

const pickers = () =>
	[...container.querySelectorAll<HTMLSelectElement>('pptx-ui-select')].filter(
		(select) => select.getAttribute('aria-label') === 'Series',
	);

function render(element: ChartPptxElement, onUpdateElement = vi.fn()) {
	act(() =>
		root.render(
			<ChartDataPanel selectedElement={element} canEdit onUpdateElement={onUpdateElement} />,
		),
	);
	return onUpdateElement;
}

function change(control: HTMLInputElement | HTMLSelectElement, value: string) {
	act(() => {
		// React tracks an input's own `value` property, so a test writes through the prototype's.
		const own = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
		if (control instanceof HTMLInputElement) own!.set!.call(control, value);
		else control.value = value;
		control.dispatchEvent(new Event('input', { bubbles: true }));
		control.dispatchEvent(new Event('change', { bubbles: true }));
	});
}

/** The point label field of the data point panel. */
const labelField = () =>
	container.querySelector<HTMLInputElement>('[title="Point Label Override"]')!;

describe('chartDataPanel after a save reordered the series', () => {
	it('keeps the picker on the picked series', () => {
		const element = chart();
		render(element);
		change(pickers()[0]!, '1');
		const [a, b, c] = element.chartData!.series;
		render({ ...element, chartData: { ...element.chartData!, series: [a!, c!, b!] } });
		expect(pickers()[0]!.value).toBe('2');
	});

	it('edits the series on screen when the model moved it before the next render', () => {
		const element = chart();
		const update = render(element);
		change(pickers()[0]!, '1');
		const [a, b, c] = element.chartData!.series;
		element.chartData!.series = [a!, c!, b!];
		change(labelField(), 'note');
		const { chartData } = update.mock.calls.at(-1)![0] as { chartData: PptxChartData };
		expect(chartData.series.map(({ name, dataLabels }) => [name, dataLabels?.length ?? 0])).toEqual(
			[
				['A', 0],
				['C', 0],
				['B', 1],
			],
		);
	});
});
