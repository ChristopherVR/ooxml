import { currentChartFormatTarget, pickChartFormatTarget } from 'ooxml-ui/pptx';
import type { ChartFormatSelection, ChartSelectionOwner } from 'ooxml-ui/pptx';
import { getContext, setContext } from 'svelte';

/**
 * The chart Format pane's state: which chart element it targets (Chart
 * Format > Current Selection, a click or double-click on the chart, the
 * context menu) and whether the pane is open. Every decision about what a
 * click hits and what an edit writes lives in `ooxml-ui/pptx`; this is only
 * the runes holder the ribbon strip, the canvas chart and the pane share.
 *
 * The target belongs to one chart element: selecting another chart reads as
 * the chart area again, as in PowerPoint, without an effect to reset it.
 */
export class ChartFormatState {
	#picked = $state.raw<ChartFormatSelection | null>(null);
	/** The pane was opened (and not closed since). */
	open = $state(false);

	/** The current target of `chart` in its data now. */
	targetFor(chart: ChartSelectionOwner | null | undefined): string {
		return currentChartFormatTarget(this.#picked, chart);
	}

	/** Make `target` the current element of `chart`. */
	setTarget(chart: ChartSelectionOwner, target: string): void {
		this.#picked = pickChartFormatTarget(chart, target);
	}

	/** Open the pane on `chart`, optionally retargeting it first. */
	openPane(chart: ChartSelectionOwner, target?: string): void {
		if (target !== undefined) {
			this.setTarget(chart, target);
		} else if (this.#picked?.elementId !== chart.id) {
			this.setTarget(chart, 'chartArea');
		}
		this.open = true;
	}

	close(): void {
		this.open = false;
	}
}

const ChartFormatContextKey = Symbol('pptx-svelte-chart-format');

/** Provide the viewer's chart format state to the canvas charts (root only). */
export function provideChartFormat(state: ChartFormatState): void {
	setContext(ChartFormatContextKey, state);
}

/** The viewer's chart format state, or undefined outside a viewer (thumbnails, tests). */
export function useChartFormat(): ChartFormatState | undefined {
	return getContext<ChartFormatState | undefined>(ChartFormatContextKey);
}
