/**
 * The chart half of `view-spec.ts`: the spec a chart element's `<pptx-three-view>` gets. Apart
 * from the SmartArt half so drawing a SmartArt graphic does not load the chart renderer.
 *
 * @module three-view/view-spec-chart
 */
import type { PptxElement } from 'ooxml-core/pptx';

import { buildChart3DSpecForElement } from '../render/chart-3d-spec';
import type { ThreeViewSpec } from './types';
import { isChart3DViewEnabled, memoised } from './view-spec';
import type { Chart3DFlags } from './view-spec';

const chartSpecs = new WeakMap<PptxElement, ThreeViewSpec | null>();
/** The last element (and its spec) seen per element id. */
const lastByIdChart = new Map<string, { element: PptxElement; view: ThreeViewSpec | null }>();

/** The (memoised) chart spec for an element, ignoring flags; `null` when it is not a 3D chart. */
export function chartThreeViewSpec(element: PptxElement): ThreeViewSpec | null {
	return memoised(element, chartSpecs, lastByIdChart, () => {
		const spec = buildChart3DSpecForElement(element);
		if (!spec || element.type !== 'chart') {
			return null;
		}
		const seriesIndexes = element.chartData?.series.map(({ idx }) => idx) ?? [];
		return { kind: 'chart', spec, seriesIndexes };
	});
}

/**
 * The spec a chart element's `<pptx-three-view>` gets, or `null` for the
 * plain 2D path (flag off for this chart type, or no 3D spec).
 */
export function resolveChartThreeViewSpec(
	element: PptxElement,
	flags: Partial<Chart3DFlags> | null | undefined,
): ThreeViewSpec | null {
	if (element.type !== 'chart' || !isChart3DViewEnabled(flags, element.chartData?.chartType)) {
		return null;
	}
	return chartThreeViewSpec(element);
}
