/**
 * The chart Format pane state: one target per chart element, defaulting to
 * the chart area, and the open flag the host, the ribbon strip, the context
 * menu and a chart double-click share.
 */
import { buildContextMenuEntries } from 'ooxml-ui/pptx';
import { describe, expect, it } from 'vitest';

import { ChartFormatPaneService } from './chart-format-pane.service';

describe('ChartFormatPaneService', () => {
	it('scopes the target to its chart and starts every other chart at the chart area', () => {
		const pane = new ChartFormatPaneService();
		expect(pane.targetFor({ id: 'c1' })).toBe('chartArea');
		pane.setTarget({ id: 'c1' }, 'series:1');
		expect(pane.targetFor({ id: 'c1' })).toBe('series:1');
		expect(pane.targetFor({ id: 'c2' })).toBe('chartArea');
		expect(pane.targetFor(null)).toBe('chartArea');
		expect(pane.open()).toBe(false);
	});

	it('follows the picked series when a save or an undo reorders them', () => {
		const chart = (...ids: number[]) => ({
			id: 'c1',
			chartData: { series: ids.map((idx) => ({ idx })) },
		});
		const pane = new ChartFormatPaneService();
		pane.setTarget(chart(0, 1, 2), 'series:1');
		expect(pane.targetFor(chart(0, 2, 1))).toBe('series:2');
		expect(pane.targetFor(chart(0, 2))).toBe('chartArea');
	});

	it('opens on a target and closes', () => {
		const pane = new ChartFormatPaneService();
		pane.openOn({ id: 'c1' }, 'axis:0');
		expect(pane.open()).toBe(true);
		expect(pane.targetFor({ id: 'c1' })).toBe('axis:0');
		pane.close();
		expect(pane.open()).toBe(false);
		pane.setTarget({ id: 'c1' }, '');
		expect(pane.targetFor({ id: 'c1' })).toBe('chartArea');
	});

	it('names the context-menu entry after the stored target', () => {
		const pane = new ChartFormatPaneService();
		pane.setTarget({ id: 'c1' }, 'legend');
		const entry = buildContextMenuEntries({
			elementType: 'chart',
			chartFormatTarget: pane.targetFor({ id: 'c1' }),
		}).find((e) => e.id === 'format-chart-element');
		expect(entry?.labelKey).toBe('pptx.contextMenu.formatLegend');
	});
});
