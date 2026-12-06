// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The Chart Design galleries on a Word chart: Chart Styles, Change Colors and Quick Layout. What a
// gallery marks as applied is read from the chart, and a pick is the shared chart edits (`chart/edit`
// `applyChartStylePreset`, `applyChartColorPalette`, `applyChartQuickLayout`), so Word applies exactly what Excel and PowerPoint apply.
// The colour palette a chart uses is kept on the chart (`DocxChart.colorPalette`, read from its
// colour style part); `chart-save.ts` writes a changed one back to that part.
import type { ChartColorScheme } from '../chart/color-palettes';
import {
	applyChartQuickLayout,
	chartQuickLayoutOf,
	chartSupportsQuickLayout,
} from '../chart/edit/quick-layout';
import {
	applyChartColorPalette,
	applyChartStylePreset,
	chartSpaceStylePreset,
} from '../chart/edit/style';
import { chartColorScheme } from '../chart/render/chart-colors';
import { THEME_SLOTS } from '../chart/render/theme-palette';
import { editDocxChart } from './chart-edit';
import { isDocxChartEditable, type DocxChart } from './chart-model';
import type { ThemeCatalog } from './theme-model';

/** Office's default colour style (Colorful Palette 1), for a chart without a colour style part. */
export const DEFAULT_DOCX_CHART_PALETTE = 10;

/** What the Chart Design galleries mark as applied on a chart. */
export interface DocxChartDesign {
	/** The Chart Styles preset whose colours the chart shows. */
	stylePreset?: string;
	/** The Change Colors palette (`cs:colorStyle/@id`). */
	colorPalette: number;
	/** The Quick Layout the chart's elements match. */
	quickLayout?: number;
	/** Whether Quick Layout applies (bar, column, line and area charts). */
	takesQuickLayout: boolean;
}

/** A pick in one of the galleries. */
export type DocxChartDesignPick =
	| { kind: 'stylePreset'; preset: string }
	| { kind: 'colorPalette'; palette: number }
	| { kind: 'quickLayout'; layout: number };

/** The galleries' state for `chart`, or undefined when it is not a classic chart that can be edited. */
export function docxChartDesign(chart: DocxChart | undefined): DocxChartDesign | undefined {
	if (!isDocxChartEditable(chart)) return undefined;
	const space = chart.chartSpace;
	const stylePreset = chartSpaceStylePreset(space);
	const quickLayout = chartQuickLayoutOf(space);
	return {
		...(stylePreset ? { stylePreset } : {}),
		colorPalette: chart.colorPalette ?? DEFAULT_DOCX_CHART_PALETTE,
		...(quickLayout !== undefined ? { quickLayout } : {}),
		takesQuickLayout: chartSupportsQuickLayout(space),
	};
}

/** Applies a gallery pick; throws when the chart cannot take it (as the shared operation does). */
export function applyDocxChartDesign(chart: DocxChart, pick: DocxChartDesignPick): DocxChart {
	if (pick.kind === 'colorPalette') {
		const from = chart.colorPalette ?? DEFAULT_DOCX_CHART_PALETTE;
		const next = editDocxChart(chart, (space) => applyChartColorPalette(space, from, pick.palette));
		return { ...next, colorPalette: pick.palette };
	}
	return editDocxChart(chart, (space) =>
		pick.kind === 'stylePreset'
			? applyChartStylePreset(space, pick.preset)
			: applyChartQuickLayout(space, pick.layout),
	);
}

/** The document theme as the colour scheme the Change Colors tiles are drawn in. */
export function docxChartColorScheme(theme: ThemeCatalog | undefined): ChartColorScheme {
	// A missing slot stays undefined, so the chart theme's Office default fills it.
	const colors = THEME_SLOTS.map((slot) => theme?.colors[slot]?.replace(/^#/u, ''));
	return chartColorScheme({ colors: colors as string[], majorFont: '', minorFont: '' });
}
