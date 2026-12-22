/**
 * chart-format-pane.service.ts: which chart element the Format pane and Chart
 * Format > Current Selection target, and whether the pane is open. Shared by
 * the chart canvas view (clicks retarget, a double-click opens), the ribbon
 * strip, the context menu and the pane host, without threading state through
 * the canvas layers.
 *
 * The target belongs to one chart element: reading it for another element
 * yields the chart area, so selecting a different chart starts over.
 *
 * Provided at the viewer level; consumers inject it `optional`.
 */
import { Injectable, signal } from '@angular/core';
import { currentChartFormatTarget, pickChartFormatTarget } from 'ooxml-ui/pptx';
import type { ChartFormatSelection, ChartSelectionOwner } from 'ooxml-ui/pptx';

@Injectable()
export class ChartFormatPaneService {
	private readonly state = signal<ChartFormatSelection | null>(null);
	/** Whether the Format pane is open. */
	readonly open = signal(false);

	/** The current target of `chart` in its data now (the chart area for any other element). */
	targetFor(chart: ChartSelectionOwner | null | undefined): string {
		return currentChartFormatTarget(this.state(), chart);
	}

	/** Make `target` the current element of `chart`. */
	setTarget(chart: ChartSelectionOwner, target: string): void {
		this.state.set(pickChartFormatTarget(chart, target));
	}

	/** Open the pane on `target` of `chart`. */
	openOn(chart: ChartSelectionOwner, target: string): void {
		this.setTarget(chart, target);
		this.open.set(true);
	}

	close(): void {
		this.open.set(false);
	}
}
