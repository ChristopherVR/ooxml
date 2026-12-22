/**
 * useChartFormatCommands: owns the chart Format pane state (current chart
 * element, open flag) and builds the {@link ChartFormatCommands} the viewer
 * provides. Edits go through `updateElementById`, which records history.
 */
import {
	currentChartFormatTarget,
	pickChartFormatTarget,
	resetChartFormatTarget,
} from 'ooxml-ui/pptx';
import type { ChartFormatSelection } from 'ooxml-ui/pptx';
import type { PptxChartData, PptxElement } from 'pptx-viewer-core';
import { useCallback, useEffect, useMemo, useState } from 'react';

import type { ChartFormatCommands } from '../components/chart-format-context';

export interface UseChartFormatCommandsInput {
	selectedElement: PptxElement | null | undefined;
	editable: boolean;
	updateElementById: (elementId: string, updates: Partial<PptxElement>) => void;
}

export function useChartFormatCommands(input: UseChartFormatCommandsInput): ChartFormatCommands {
	const { selectedElement, editable, updateElementById } = input;
	const chart = selectedElement?.type === 'chart' ? selectedElement : null;
	const chartId = chart?.id ?? null;
	// The element is remembered per chart, so another selection starts on the
	// chart area, while a right-click that selects a chart can name its element first.
	const [picked, setPicked] = useState<ChartFormatSelection | null>(null);
	const [paneOpen, setPaneOpen] = useState(false);
	// The key the picked element has in the data now: a save or an undo may move its series.
	const target = currentChartFormatTarget(picked, chart);
	useEffect(() => {
		if (!chartId) {
			setPaneOpen(false);
		}
	}, [chartId]);
	const setTarget = useCallback(
		(next: string, forChart?: PptxElement) => {
			const owner = forChart ?? chart;
			setPicked(owner && pickChartFormatTarget(owner, next));
		},
		[chart],
	);
	const openPane = useCallback(
		(next?: string) => {
			if (next) {
				setTarget(next);
			}
			setPaneOpen(true);
		},
		[setTarget],
	);
	const closePane = useCallback(() => setPaneOpen(false), []);
	const applyChartData = useCallback(
		(chartData: PptxChartData) => {
			if (editable && chartId) {
				updateElementById(chartId, { chartData } as Partial<PptxElement>);
			}
		},
		[editable, chartId, updateElementById],
	);
	const chartData = chart?.type === 'chart' ? chart.chartData : undefined;
	const reset = useCallback(() => {
		if (chartData) {
			applyChartData(resetChartFormatTarget(chartData, currentChartFormatTarget(picked, chart)));
		}
	}, [chartData, picked, chart, applyChartData]);
	return useMemo(
		() => ({
			chart,
			editable,
			target,
			paneOpen: paneOpen && Boolean(chart),
			setTarget,
			openPane,
			closePane,
			applyChartData,
			reset,
		}),
		[chart, editable, target, paneOpen, setTarget, openPane, closePane, applyChartData, reset],
	);
}
