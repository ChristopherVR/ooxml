// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Charts in a Word document: reads each chart part through the format-neutral `chart` area into
// the host model (`chart-model.ts`). A chart that is not edited keeps its part, relationships and
// embedded workbook untouched; an edited one (`chart-edit.ts`) is written back with the shared
// chart writer and its workbook updated (`chart-save.ts`). The drawing is painted from the cached
// values by the shared chart painter (`chart-paint.ts`). Loaded only for a document with a chart.
import { chartColorStyleId } from '../chart/color-style';
import { isChartExRoot, parseChartExSpace } from '../chart/ex/parse';
import { chartSpacePictureSources } from '../chart/picture-parts';
import { chartPointBudget, type ChartPointBudget } from '../chart/point-limit';
import { parseChartSpace } from '../chart/parse-space';
import { readChartFormatting } from '../chart/read-formatting';
import { parseChartUserShapes } from '../chart/user-shapes';
import { chartExSummaryFromModel } from '../chart/render/summary-from-chartex';
import { parseXml } from '../xml/index';
import { parseRelationships, relationshipsPartFor, resolvePartPath } from '../opc/index';
import type { Block } from './model';
import { chartsIn, PACKAGE_RELATIONSHIP_TYPE, type DocxChart } from './chart-model';

export {
	CHART_GRAPHIC_URI,
	CHARTEX_GRAPHIC_URI,
	CHART_NOTICE,
	chartsIn,
	documentDrawingBlocks,
	parseChartGraphic,
	type DocxChart,
} from './chart-model';

/**
 * Reads the chart part (and its relationships) into the model. Never throws; problems go to
 * `issues`. With `readBytes`, the pictures of its picture fills are read into
 * `chartSpace.pictureSources` so the painter draws them.
 */
export async function resolveChartPart(
	chart: DocxChart,
	readText: (partName: string) => Promise<string | undefined>,
	readBytes?: (partName: string) => Promise<Uint8Array | undefined>,
	pointBudget: ChartPointBudget = chartPointBudget(),
): Promise<void> {
	if (!chart.partName) return;
	try {
		const xml = await readText(chart.partName);
		if (xml === undefined) {
			chart.issues.push({
				code: 'CHART_PART_MISSING',
				message: `The chart part ${chart.partName} is not in the package.`,
			});
			return;
		}
		const root = parseXml(xml, { label: 'Chart part' }).documentElement;
		if (isChartExRoot(root)) {
			const parsed = parseChartExSpace(root, { pointBudget });
			const extended = chartExSummaryFromModel(parsed.chartExSpace);
			chart.chartExSpace = parsed.chartExSpace;
			chart.issues.push(...parsed.issues);
			const rels = parseRelationships(await readText(relationshipsPartFor(chart.partName)));
			const id = parsed.chartExSpace.chartData.externalData?.relId;
			const rel = id ? rels.get(id) : undefined;
			if (rel && rel.mode !== 'External' && rel.type === PACKAGE_RELATIONSHIP_TYPE)
				chart.workbookPartName = resolvePartPath(chart.partName, rel.target);
			chart.layoutId = extended.layoutId;
			if (extended.summary) {
				chart.chartEx = extended.summary;
				if (extended.summary.title) chart.title = extended.summary.title;
			} else
				chart.issues.push({
					code: 'CHARTEX_FAMILY_NOT_DRAWN',
					message: `The extended chart family ${extended.layoutId || 'unknown'} is not drawn.`,
				});
			return;
		}
		const { chartSpace, issues } = parseChartSpace(root, { pointBudget });
		chart.chartSpace = chartSpace;
		chart.issues.push(...issues);
		const title = chartSpace.autoTitleDeleted ? undefined : chartSpace.title?.text;
		if (title) chart.title = title;
		if (chartSpace.plotArea.groups.length) {
			const formatting = readChartFormatting(root);
			if (formatting) chart.formatting = formatting;
		}
		const rels = parseRelationships(await readText(relationshipsPartFor(chart.partName)));
		const dataRelId = chartSpace.externalDataRelId;
		const dataRel = dataRelId ? rels.get(dataRelId) : undefined;
		if (dataRel && dataRel.mode !== 'External' && dataRel.type === PACKAGE_RELATIONSHIP_TYPE)
			chart.workbookPartName = resolvePartPath(chart.partName, dataRel.target);
		const colorsRel = [...rels.values()].find(
			(rel) => rel.mode !== 'External' && rel.type.endsWith('/chartColorStyle'),
		);
		const colorsXml =
			colorsRel && (await readText(resolvePartPath(chart.partName, colorsRel.target)));
		const palette = colorsXml ? chartColorStyleId(colorsXml) : undefined;
		if (palette !== undefined) chart.colorPalette = palette;
		const shapesRel = chartSpace.userShapesRelId ? rels.get(chartSpace.userShapesRelId) : undefined;
		if (shapesRel && shapesRel.mode !== 'External') {
			const drawingPart = resolvePartPath(chart.partName, shapesRel.target);
			const drawingXml = await readText(drawingPart);
			try {
				const read = drawingXml ? parseChartUserShapes(drawingXml, drawingPart) : undefined;
				if (read?.anchors.length) chart.userShapes = read.anchors;
				if (read) chart.issues.push(...read.issues);
			} catch {
				chart.issues.push({
					code: 'CHART_DRAWING_UNREADABLE',
					message: `The shapes over the chart (${drawingPart}) could not be read; the part is kept.`,
				});
			}
		}
		if (readBytes) {
			if (
				chart.workbookPartName &&
				chartSpace.plotArea.axes.some(
					(axis) => axis.kind === 'date' && axis.numberFormat?.sourceLinked,
				)
			) {
				const workbook = chart.workbookPartName;
				const { readDateAxisSourceFormats } = await import('../chart/workbook/date-axis-formats');
				await readDateAxisSourceFormats(chartSpace, () => readBytes(workbook)).catch(() => {
					// Broken or unavailable workbook, so the axis still has its cached chart format.
				});
			}
			const pictures = await chartSpacePictureSources(chartSpace, chart.partName, rels, readBytes);
			if (Object.keys(pictures).length) chartSpace.pictureSources = pictures;
		}
	} catch (error) {
		chart.issues.push({
			code: 'CHART_PART_UNREADABLE',
			message: `The chart part ${chart.partName} could not be read: ${error instanceof Error ? error.message : String(error)}`,
		});
	}
}

/** Reads the part of every chart in `blocks` (body, headers, footers, notes) through `readText`. */
export async function resolveDocumentCharts(
	blocks: Block[],
	readText: (partName: string) => Promise<string | undefined>,
	readBytes?: (partName: string) => Promise<Uint8Array | undefined>,
): Promise<void> {
	const pointBudget = chartPointBudget();
	for (const chart of chartsIn(blocks))
		await resolveChartPart(chart, readText, readBytes, pointBudget);
}
