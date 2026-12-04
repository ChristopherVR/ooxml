// The chart engine `chart-engine.ts` loads on demand: everything the DOM renderer and the
// viewers' chart editing reach only once a deck has a chart.
export { chartFormatTargetFromEvent } from '../render/chart-format/chart-format-hit-test';
export { renderChartElement, renderChartSvgElement, resolveChartPalette } from './elements/chart';
