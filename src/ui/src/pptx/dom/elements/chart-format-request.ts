// The event a selected chart sends its host, kept apart from `chart-editable.ts` so a host that
// listens for it does not load the chart engine with the listener.

/**
 * Bubbling event a selected chart dispatches with the chart element a press
 * (or double-click, `open: true`) landed on, for the host's chart Format pane
 * and Chart Format > Current Selection.
 */
export const CHART_FORMAT_REQUEST_EVENT = 'pptx-chart-format-request';
export type ChartFormatRequestEvent = CustomEvent<{
	elementId: string;
	target: string;
	open: boolean;
}>;
