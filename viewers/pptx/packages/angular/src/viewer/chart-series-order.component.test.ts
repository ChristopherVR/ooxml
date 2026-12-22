/**
 * The per-point and marker panels after a save reordered the chart's series.
 *
 * No Angular TestBed (see `vitest.config.ts`): the components are instantiated
 * directly with inputs stubbed as signals.
 */
import { Injector, runInInjectionContext, signal } from '@angular/core';
import type { ChartPptxElement } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { ChartDatapointMarkerOptionsComponent } from './chart-datapoint-marker-options.component';
import { ChartDatapointOptionsComponent } from './chart-datapoint-options.component';
import { ChartMarkerOptionsComponent } from './chart-marker-options.component';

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

function pick(value: string): Event {
	const select = document.createElement('select');
	const option = document.createElement('option');
	option.value = value;
	select.append(option);
	select.value = value;
	return { target: select } as unknown as Event;
}

function change(value: string): Event {
	const input = document.createElement('input');
	input.value = value;
	return { target: input } as unknown as Event;
}

/** The handlers and state the tests reach; the template calls them in the app. */
interface Panel {
	elementChange: { emit: (element: ChartPptxElement) => void };
	series: () => unknown[];
	activeIndex: () => number;
	onSeries: (event: Event) => void;
	onFill: (index: number, event: Event) => void;
}

function create(type: new () => unknown, element: ChartPptxElement) {
	const panel = runInInjectionContext(
		Injector.create({ providers: [] }),
		() => new type(),
	) as Panel;
	const input = signal(element);
	Object.assign(panel, { element: input, canEdit: signal(true) });
	const emit = vi.spyOn(panel.elementChange, 'emit').mockImplementation(() => {});
	// What the template lists, read once before the model changes.
	panel.series();
	return { panel, input, emit };
}

function reorder(element: ChartPptxElement): void {
	const [a, b, c] = element.chartData!.series;
	element.chartData!.series = [a, c, b];
}

describe('chart panels after a save reordered the series', () => {
	it.each([ChartDatapointOptionsComponent, ChartDatapointMarkerOptionsComponent])(
		'keeps the picker on the picked series and edits it where it is',
		(type) => {
			const element = chart();
			const { panel, input, emit } = create(type, element);
			panel.onSeries(pick('1'));
			expect(panel.activeIndex()).toBe(1);
			reorder(element);
			panel.onFill(0, change('#ff0000'));
			const { series } = emit.mock.calls[0][0].chartData!;
			expect(series.map(({ name, dataPoints }) => [name, dataPoints?.length ?? 0])).toEqual([
				['A', 0],
				['C', 0],
				['B', 1],
			]);
			input.set({ ...element });
			expect(panel.activeIndex()).toBe(2);
		},
	);

	it('edits the marker of the series on screen, and drops an edit of a removed one', () => {
		const element = chart();
		const { panel, emit } = create(ChartMarkerOptionsComponent, element);
		reorder(element);
		panel.onFill(1, change('#ff0000'));
		const { series } = emit.mock.calls[0][0].chartData!;
		expect(series.map(({ name, marker }) => [name, marker !== undefined])).toEqual([
			['A', false],
			['C', false],
			['B', true],
		]);
		element.chartData!.series = element.chartData!.series.slice(0, 2);
		panel.onFill(1, change('#ff0000'));
		expect(emit).toHaveBeenCalledOnce();
	});
});
