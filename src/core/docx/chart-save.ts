// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Saving Word charts. An edited chart (its `chartSpace` differs from the loaded one) is written
// back to its own part with the shared chart writer, and the embedded workbook its
// `c:externalData` names is brought in line with the new caches cell for cell
// (`chart/workbook`), so Word's Edit Data opens the edited numbers. A chart inserted in this
// session gets a new chart part, its relationships, a new embedded workbook in the standard
// layout and content types, the parts Word itself writes for Insert > Chart (minus the optional
// chart style and colour parts, which Word does not require). Charts that were not edited are
// never touched, so their parts stay byte for byte.
import type JSZip from 'jszip';
import { applyChartExPartEdits } from './chart-ex-save';
import {
	CHART_MEDIA_FOLDERS,
	appendChartWorkbookSheet,
	chartIssuesLostOnWrite,
	chartSpaceRangeConflicts,
	isEmbeddedXlsxPart,
	needsChartDataSheet,
	rebaseChartData,
	embedChartPartPictures,
	embedChartSpacePictures,
	parseChartSpace,
	writeChartSpaceOverSource,
	chartColorStyleXml,
	chartSpaceWorkbookWrites,
	findChartColorPalette,
	saveChartWorkbookUpdates,
	writeChartPartWithWorkbook,
	writeChartExPartWithWorkbook,
	type ChartExSpace,
	type ChartSpace,
	type ChartWorkbookIssue,
} from '../chart/index';
import { chartsIn, documentDrawingBlocks, type DocxChart } from './chart';
import type { DocumentModel } from './model';
import { isNewDocxChart } from './chart-edit';
import { parseRelationships, relationshipsPartFor, resolvePartPath } from '../opc/index';
import { saveEnvironmentOf } from '../opc/reproducible';

/** The new workbook in the document theme's body font, dated as the save dates its entries. */
function workbookOptions(zip: JSZip) {
	const { minorFont, zipDate } = saveEnvironmentOf(zip);
	return { zipDate, ...(minorFont && { minorFont }) };
}

/**
 * Writes the parts of a chart inserted in this session: the chart part, its relationships, its
 * embedded workbook and their content types. Returns the new chart part's name.
 */
export async function writeNewChartPart(zip: JSZip, space: ChartSpace): Promise<string> {
	const { partName } = await writeChartPartWithWorkbook(zip, space, {
		chartFolder: 'word/charts/',
		embeddingsFolder: 'word/embeddings/',
		workbook: workbookOptions(zip),
	});
	await embedChartPartPictures(zip, partName, CHART_MEDIA_FOLDERS.docx, space.pictureSources);
	return partName;
}

/** {@link writeNewChartPart} for an extended chart: `chartExN.xml`, relationships and workbook. */
export async function writeNewChartExPart(zip: JSZip, space: ChartExSpace): Promise<string> {
	const { partName } = await writeChartExPartWithWorkbook(zip, space, {
		chartFolder: 'word/charts/',
		embeddingsFolder: 'word/embeddings/',
		workbook: workbookOptions(zip),
	});
	return partName;
}

/** Writes one edited chart part and updates its workbook; problems go to `report`. */
async function saveEditedChart(
	zip: JSZip,
	chart: DocxChart & { partName: string; chartSpace: ChartSpace },
	report: (issue: ChartWorkbookIssue) => void,
): Promise<void> {
	const source = await zip.file(chart.partName)?.async('string');
	if (!source) throw new Error('The source chart part is missing.');
	// Pictures chosen in the Format pane become media parts of the chart part.
	const space = await embedChartSpacePictures(
		zip,
		chart.partName,
		CHART_MEDIA_FOLDERS.docx,
		chart.chartSpace,
	);
	const previous = parseChartSpace(source);
	const writes = chartSpaceWorkbookWrites(space, previous.chartSpace);
	const structural =
		needsChartDataSheet(writes) || chartSpaceRangeConflicts(space, previous.chartSpace).length > 0;
	const name = chart.workbookPartName;
	if (structural && space.externalDataRelId && name && isEmbeddedXlsxPart(name)) {
		if (chartIssuesLostOnWrite([...previous.issues, ...chart.issues]).length)
			throw new Error('Cannot move incomplete chart data onto a new worksheet.');
		const bytes = await zip.file(name)?.async('uint8array');
		if (!bytes) throw new Error('The embedded chart workbook is missing.');
		let rebased: ChartSpace | undefined;
		const allocated = await appendChartWorkbookSheet(bytes, (sheet) => {
			const layout = rebaseChartData(space, sheet);
			rebased = layout.chartSpace;
			return layout.rows;
		});
		const xml = writeChartSpaceOverSource(source, rebased!);
		zip.file(name, allocated.bytes);
		zip.file(chart.partName, xml);
		return;
	}
	zip.file(chart.partName, writeChartSpaceOverSource(source, space));
	await saveChartWorkbookUpdates(
		{
			read: async (partName) => zip.file(partName)?.async('uint8array'),
			write: (partName, bytes) => {
				zip.file(partName, bytes);
			},
		},
		chart.partName,
		chart.chartSpace.externalDataRelId
			? chart.workbookPartName
				? { partName: chart.workbookPartName }
				: { external: true }
			: undefined,
		writes,
		{ report },
	);
}

/**
 * Records a Change Colors pick in the chart's colour style part (`cs:colorStyle`), keeping what it
 * holds besides the palette. A chart without that part keeps its recoloured series only, as Word
 * accepts a chart part without a colour style.
 */
async function saveChartColorStyle(zip: JSZip, partName: string, palette: number): Promise<void> {
	const style = findChartColorPalette(palette);
	const rels = parseRelationships(await zip.file(relationshipsPartFor(partName))?.async('string'));
	const rel = [...rels.values()].find(
		(entry) => entry.mode !== 'External' && entry.type.endsWith('/chartColorStyle'),
	);
	if (!style || !rel) return;
	const target = resolvePartPath(partName, rel.target);
	const source = await zip.file(target)?.async('string');
	zip.file(target, chartColorStyleXml(style, source));
}

/**
 * Saves every chart of `model` whose part was loaded and whose model was edited since `base`.
 * Returns the workbook issues met (data saved to the chart cache only).
 */
export async function applyChartPartEdits(
	zip: JSZip,
	model: DocumentModel,
	base: DocumentModel | undefined,
): Promise<ChartWorkbookIssue[]> {
	const issues: ChartWorkbookIssue[] = [];
	await applyChartExPartEdits(zip, model, base);
	if (!base) return issues;
	const loaded = new Map<string, { space: string; palette: number | undefined }>();
	for (const chart of chartsIn(documentDrawingBlocks(base)))
		if (chart.partName && chart.chartSpace)
			loaded.set(chart.partName, {
				space: JSON.stringify(chart.chartSpace),
				palette: chart.colorPalette,
			});
	const saved = new Set<string>();
	for (const chart of chartsIn(documentDrawingBlocks(model))) {
		const { partName, chartSpace } = chart;
		if (!partName || !chartSpace || isNewDocxChart(chart) || saved.has(partName)) continue;
		const before = loaded.get(partName);
		if (!before) continue;
		const recoloured = chart.colorPalette !== undefined && chart.colorPalette !== before.palette;
		const edited = before.space !== JSON.stringify(chartSpace);
		if (!edited && !recoloured) continue;
		saved.add(partName);
		if (edited)
			await saveEditedChart(zip, { ...chart, partName, chartSpace }, (issue) => issues.push(issue));
		if (recoloured) await saveChartColorStyle(zip, partName, chart.colorPalette!);
	}
	return issues;
}
