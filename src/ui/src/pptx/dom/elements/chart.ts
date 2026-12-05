import type { PptxChartData } from 'ooxml-core/pptx';
import {
	buildChartViewModel,
	chartPlaceholderLabel,
	getContainerStyle,
	getFrameEffectStyle,
	resolveChartPalette as resolveSharedChartPalette,
	resolveChartKind,
	resolveChartThreeViewSpec,
	resolveRevealedChartData,
} from '../../index';

import type { Translator } from '../../i18n/translator';
import { createEl } from '../dom';
import { subscribeChartPixelRepaint } from '../chart-pixel-subscriptions';
import type { ElementRenderer } from '../types';
import { attachChartEditing } from './chart-editable';
import { renderChartViewModelSvg } from './chart-svg';
import {
	isChart3DEditable,
	mountThreeViewInto,
	rendering3DFlagsOf,
	selectedChartPartOf,
	wireChartThreeViewEvents,
} from './three-view';

interface ChartViewModelCacheEntry {
	width: number;
	height: number;
	paletteKey: string;
	vm: ReturnType<typeof buildChartViewModel>;
}

const chartViewModelCache = new WeakMap<PptxChartData, ChartViewModelCacheEntry>();

/**
 * Renderer for `chart` elements: the flat SVG below, upgraded to the shared
 * `<pptx-three-view>` 3D scene when the host opted this raw `c:chartType`
 * into 3D (`PptxViewerOptions.barChart3D` / `lineChart3D` / `areaChart3D` /
 * `pieChart3D` / `surfaceChart3D`; `resolveChartThreeViewSpec` decides). The
 * SVG becomes the element's slotted fallback, and a 3D mark's click/drag
 * feeds the SAME `onChartPartSelect` / `onChartPointChange` path as a 2D one.
 */
export const renderChartElement: ElementRenderer = (element, zIndex, context) => {
	const wrapper = renderChartSvgElement(element, zIndex, context);
	const spec = wrapper ? resolveChartThreeViewSpec(element, rendering3DFlagsOf(context)) : null;
	if (!wrapper || !spec) {
		return wrapper;
	}
	const view = mountThreeViewInto(context.document, wrapper, {
		spec,
		interactive: isChart3DEditable(element, context),
		selectedPart: selectedChartPartOf(element, context),
		textStyle: context.presentationStates?.get(element.id)?.textStyle,
	});
	wireChartThreeViewEvents(view, element, context, wrapper);
	return wrapper;
};

/**
 * The flat SVG chart renderer: an inline SVG built from the shared
 * `buildChartViewModel` engine (`pptx-viewer-shared`), projected to DOM by
 * `renderChartViewModelSvg`. Covers every kind the shared engine builds:
 *
 *   - bar / column (clustered, stacked, percentStacked), line / line3D,
 *     area / area3D, scatter, bubble, pie / doughnut / pie3D / ofPie, radar,
 *     including secondary / log / display-unit value axes plus trendline /
 *     error-bar / axis-title / data-table overlays
 *   - combo, stock, surface, treemap, waterfall, regionMap, funnel, sunburst,
 *     histogram, boxWhisker (sibling shared modules)
 *
 * Unsupported chart types and charts without series data render a labelled
 * placeholder box, mirroring Vue's `ChartRenderer.vue` fallback.
 *
 * Series colours resolve exactly like the Vue binding: an explicit parsed
 * `chartData.colorPalette` wins, otherwise the style-id-aware palette
 * (`getChartStylePalette`), threaded into the shared engine as `colorPalette`.
 *
 * Exported so the 3D path above can build it as the scene's fallback.
 */
export const renderChartSvgElement: ElementRenderer = (element, zIndex, context) => {
	if (element.type !== 'chart') {
		return null;
	}
	const doc = context.document;

	const container = createEl(
		doc,
		'div',
		'pptxv-element pptxv-chart',
		// The chart area's outer shadow and glow sit on the frame, outside the chart.
		{ ...getContainerStyle(element, zIndex), ...getFrameEffectStyle(element) },
	);
	container.dataset.elementId = element.id;

	// Native staged chart build (`p:bldChart`): during a running presentation the
	// controller surfaces a `build`/`chartReveal` descriptor that trims the
	// chart to the stages revealed so far. Mirrors Vue's `ChartRenderer` reveal.
	const animationState = context.presentationStates?.get(element.id);
	const chartData = element.chartData
		? resolveRevealedChartData(element.chartData, animationState)
		: element.chartData;
	if (!chartData || chartData.series.length === 0) {
		container.appendChild(renderChartPlaceholder(doc, chartData?.chartType ?? 'bar', context.t));
		return container;
	}

	const kind = resolveChartKind(chartData.chartType ?? 'bar');
	if (kind === 'unsupported') {
		container.appendChild(renderChartPlaceholder(doc, chartData.chartType, context.t));
		return container;
	}

	// Square chart kinds stay circular regardless of the element's aspect;
	// cartesian charts stretch to fill the element box.
	const preserveAspectRatio: 'none' | 'xMidYMid meet' =
		kind === 'pie' || kind === 'doughnut' || kind === 'radar' || kind === 'regionMap'
			? 'xMidYMid meet'
			: 'none';

	/**
	 * Project `data` into the container, replacing any SVG already there.
	 *
	 * Reused as the repaint hook for on-canvas value dragging: the drag previews
	 * locally (no editor round trip per pointermove) and commits once on release.
	 */
	const paint = (
		data: PptxChartData,
		target: HTMLElement = container,
		bypassCache = false,
	): void => {
		const palette = resolveChartPalette(data);
		let vm: ReturnType<typeof buildChartViewModel>;
		if (!bypassCache && !animationState) {
			const paletteKey = palette.join(',');
			const cached = chartViewModelCache.get(data);
			if (
				cached &&
				cached.width === element.width &&
				cached.height === element.height &&
				cached.paletteKey === paletteKey
			) {
				vm = cached.vm;
			} else {
				const themedElement = {
					...element,
					chartData: { ...data, colorPalette: palette },
				};
				vm = buildChartViewModel(themedElement);
				chartViewModelCache.set(data, {
					width: element.width,
					height: element.height,
					paletteKey,
					vm,
				});
			}
		} else {
			// Thread the resolved palette into the shared engine (non-destructively)
			// so `seriesColor` / `paletteColor` produce the binding's colours.
			const themedElement = {
				...element,
				chartData: { ...data, colorPalette: palette },
			};
			vm = buildChartViewModel(themedElement);
		}
		target.querySelector('svg')?.remove();
		target.appendChild(
			renderChartViewModelSvg(doc, vm, preserveAspectRatio, (key) => context.t(key)),
		);
	};

	paint(chartData);
	attachChartEditing(container, element, context, paint);

	// An untargeted bar3D extrusion face whose fill is picture-only samples a
	// colour from the picture ASYNCHRONOUSLY (see `chart-bar3d-face-picture-
	// sample.ts`'s module doc for the COM-verified ground truth this
	// reproduces); `buildChartViewModel` only ever sees whatever is already
	// cached, so this repaints once a sample lands. A stage/host explicitly
	// disposes this subscription before removing its DOM; the disconnected
	// check remains a fallback for low-level consumers that omit disposal.
	subscribeChartPixelRepaint(container, (target) => paint(chartData, target, true));

	return container;
};

/**
 * Resolve the colour palette for a chart: the shared `resolveChartPalette`
 * (the parsed colour-style palette, else the chart style over the deck theme).
 */
export function resolveChartPalette(chartData: PptxChartData): string[] {
	return resolveSharedChartPalette(chartData);
}

/** Labelled placeholder for unsupported / empty charts (mirrors Vue's). */
function renderChartPlaceholder(doc: Document, chartType: string, t: Translator): HTMLElement {
	const placeholder = createEl(doc, 'div', 'pptxv-placeholder pptxv-chart-placeholder', {
		display: 'flex',
		alignItems: 'center',
		justifyContent: 'center',
		width: '100%',
		height: '100%',
		fontSize: '11px',
		color: '#475569',
		background: '#f1f5f9',
		border: '1px dashed #cbd5e1',
		boxSizing: 'border-box',
	});
	placeholder.textContent = chartPlaceholderLabel(chartType, (key, params) => t(key, params));
	return placeholder;
}
