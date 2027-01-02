import { categoryRunStarts, currentCategoryLevels } from 'ooxml-core/chart';
import type { PptxChartAxisFormatting, PptxChartData } from 'ooxml-core/pptx';

import { chartAxisTextStyle } from './chart-axis-style';
import { categoryX } from './chart-category-position';
import { DEFAULT_CHART_TEXT_PX, chartFontPx } from './chart-font';
import type { PlotLayout, SvgText } from './chart-view-model';

interface LabelGroup {
	text: string;
	start: number;
	end: number;
}

/** The runs of one level; `starts` marks where each begins (`categoryRunStarts`). */
function groupedLabels(
	values: ReadonlyArray<string>,
	starts: ReadonlyArray<boolean> | undefined,
): LabelGroup[] {
	const groups: LabelGroup[] = [];
	values.forEach((text, index) => {
		const previous = groups[groups.length - 1];
		if (previous && !starts?.[index]) {
			previous.end = index;
		} else {
			groups.push({ text, start: index, end: index });
		}
	});
	return groups;
}

/** Rendered font size and row height of the category labels under `axis`. */
function labelRow(axis: PptxChartAxisFormatting | undefined): { fontPx: number; height: number } {
	// Band height tracks the rendered px size (axis.fontSize is parsed in points).
	const fontPx = axis?.fontSize !== undefined ? chartFontPx(axis.fontSize) : DEFAULT_CHART_TEXT_PX;
	return { fontPx, height: Math.max(fontPx, 8) + 4 };
}

/** The height of the parent label rows under the leaf row of a multi-level category axis. */
export function parentCategoryRowsHeight(
	chartData: Pick<PptxChartData, 'axes' | 'categories' | 'categoryLevels'>,
): number {
	const axis = chartData.axes?.find((candidate) => candidate.axisType === 'catAx');
	const levels = currentCategoryLevels(chartData.categories, chartData.categoryLevels);
	const rows = axis?.noMultiLevelLabels ? 1 : (levels?.length ?? 1);
	return Math.max(0, rows - 1) * labelRow(axis).height;
}

/** Build leaf and grouped parent category labels in separate axis bands. */
export function buildMultiLevelCategoryLabels(
	categoryLabels: ReadonlyArray<string>,
	categoryLevels: ReadonlyArray<ReadonlyArray<string>> | undefined,
	sourceIndices: ReadonlyArray<number>,
	layout: PlotLayout,
	spacing: 'bar' | 'line',
	axis: PptxChartAxisFormatting | undefined,
	labelY: number,
	labelsAbove: boolean,
	offset: number,
): SvgText[] {
	const sourceLevels = categoryLevels?.length ? categoryLevels : [categoryLabels];
	const levels = axis?.noMultiLevelLabels ? sourceLevels.slice(0, 1) : sourceLevels;
	const skip = Math.max(1, axis?.tickLabelSkip ?? 1);
	const textAnchor: SvgText['textAnchor'] =
		axis?.labelAlignment === 'l' ? 'start' : axis?.labelAlignment === 'r' ? 'end' : 'middle';
	const direction = labelsAbove ? -1 : 1;
	const { fontPx, height: bandHeight } = labelRow(axis);
	// `SvgText.y` is the ALPHABETIC BASELINE (this is the one label emitter that
	// does not set `dominant-baseline`), so `offset` - the gap `c:lblOffset` asks
	// for between the axis and its labels - only becomes a real gap once the
	// glyph ascent is added below the axis, or the descent removed above it.
	// Without this the ink of a label under the axis starts ~0.8 em higher than
	// intended and crowds the plot: measured against PowerPoint the gap was 1.2px
	// where it should be 17.6px.
	const baselineShift = labelsAbove ? -0.2 * fontPx : 0.8 * fontPx;
	const shown = levels.map((level) => sourceIndices.map((sourceIndex) => level[sourceIndex] ?? ''));
	const starts = categoryRunStarts(shown);
	return shown.flatMap((values, levelIndex) =>
		groupedLabels(values, starts[levelIndex]).flatMap((group) => {
			if (!group.text || group.start % skip !== 0) {
				return [];
			}
			const startX = categoryX(group.start, sourceIndices.length, layout, spacing);
			const endX = categoryX(group.end, sourceIndices.length, layout, spacing);
			return [
				{
					kind: 'text' as const,
					x: (startX + endX) / 2,
					y: labelY + direction * (offset + levelIndex * bandHeight) + baselineShift,
					text: group.text,
					textAnchor,
					...chartAxisTextStyle(axis),
				},
			];
		}),
	);
}
