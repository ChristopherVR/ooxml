// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Charts in a Word document, the host side: the `w:drawing` whose `a:graphicData` holds
// `c:chart r:id` (placement, relationship, part name) and where charts are in a document. Reading
// the chart part (`chart.ts`), painting (`chart-paint.ts`) and saving (`chart-save.ts`) need the
// shared chart engine, which a document without a chart never loads (`chart-engine.ts`); this
// module only names its types.
import type {
	ChartExSpace,
	ChartParseIssue,
	ChartSpace,
	ChartStyleDefinition,
	ChartSummary,
} from '../chart/index';
import { chartIssuesLostOnWrite } from '../chart/lost-on-write';
import { resolvePartPath } from '../opc/index';
import type { ThemeColorScheme } from '../drawingml/theme-model';
import type { Block, DocumentModel } from './model';
import type { GroupShapeChild } from './shape-model';
import type { Relationship } from './package-parts';
import type { ThemeCatalog } from './theme-model';
import { forEachParagraph } from './parse-warnings';
import { sharedRecord } from './shared-state';
import { getR, isElement, type XmlElement } from './xml';

/** The `a:graphicData/@uri` of a chart. */
export const CHART_GRAPHIC_URI = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
/** The `a:graphicData/@uri` of an extended chart (waterfall, histogram...). */
export const CHARTEX_GRAPHIC_URI = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
const CHART_RELATIONSHIP_TYPE =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
const CHARTEX_RELATIONSHIP_TYPE = 'http://schemas.microsoft.com/office/2014/relationships/chartEx';
export const PACKAGE_RELATIONSHIP_TYPE =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package';

/** A chart (`c:chart` in a `w:drawing`). An unedited chart part is preserved byte for byte. */
export interface DocxChart {
	/** `inline` (`wp:inline`) or `anchor` (`wp:anchor`, floating). */
	placement: 'inline' | 'anchor';
	/** `wp:docPr/@name` and `@id`. */
	name?: string;
	id?: string;
	/** `c:chart/@r:id`, in the part that holds the drawing. */
	relId?: string;
	/** The chart part, e.g. `word/charts/chart1.xml`, once the relationship resolves. */
	partName?: string;
	/** The parsed chart part (`c:chartSpace`); absent when the part could not be read. */
	chartSpace?: ChartSpace;
	/** Editable neutral model of an Office 2016 extended chart part. */
	chartExSpace?: ChartExSpace;
	/** Structural data edits are allocated to a fresh embedded worksheet on save. */
	chartExRebaseData?: boolean;
	/**
	 * An extended chart (`cx:chartSpace`): `layoutId` names its family and `chartEx` is the summary
	 * of the families the painter draws (waterfall, histogram, treemap, sunburst). `chartSpace` is absent for these.
	 */
	layoutId?: string;
	chartEx?: ChartSummary;
	/** Direct formatting read from the chart part (`readChartFormatting`), for painting. */
	formatting?: ChartStyleDefinition;
	/** The Office colour style id of the part's `chartColorStyle` relationship, when present. */
	colorPalette?: number;
	/** The chart title text, when the chart shows one. */
	title?: string;
	/** The embedded workbook part holding the chart data (`c:externalData`), when it is in the package. */
	workbookPartName?: string;
	/** What this model does and does not provide. */
	notice: string;
	/** Problems met resolving and reading the chart part, and what the chart model does not cover. */
	issues: ChartParseIssue[];
}

/** The honest status shown with every chart. */
export const CHART_NOTICE =
	'The chart is drawn from the values cached in its part (bar, column, line, area, pie, doughnut, scatter, bubble, stock and radar charts, bar and line combinations with a secondary axis, waterfalls, histograms, treemaps and sunbursts; other kinds show a labelled frame). Classic charts can be edited (type, title, legend and data); the edited part and its embedded workbook are saved, and charts that are not edited are preserved unchanged. Extended charts (waterfall, histogram, treemap, sunburst and other chartex families) are read-only.';

/** Reads the host side of a chart graphic. Synchronous: resolves the relationship, reads no part. */
export function parseChartGraphic(
	graphicData: XmlElement,
	docPr: XmlElement | undefined,
	rels: ReadonlyMap<string, Relationship>,
	isAnchor: boolean,
): DocxChart {
	const element = Array.from(graphicData.childNodes).find(
		(node): node is XmlElement => isElement(node) && node.localName === 'chart',
	);
	const relId = getR(element, 'id') || undefined;
	const issues: ChartParseIssue[] = [];
	let partName: string | undefined;
	const rel = relId ? rels.get(relId) : undefined;
	if (!relId)
		issues.push({
			code: 'CHART_RELATIONSHIP_MISSING',
			message: 'The graphic has no c:chart/@r:id.',
		});
	else if (!rel || rel.mode === 'External')
		issues.push({
			code: 'CHART_RELATIONSHIP_UNRESOLVED',
			message: `Chart relationship ${relId} does not point at a part in this package.`,
		});
	else {
		if (rel.type !== CHART_RELATIONSHIP_TYPE && rel.type !== CHARTEX_RELATIONSHIP_TYPE)
			issues.push({
				code: 'CHART_RELATIONSHIP_TYPE',
				message: `Chart relationship ${relId} has type ${rel.type}, expected ${CHART_RELATIONSHIP_TYPE}.`,
			});
		partName = resolvePartPath('word/document.xml', rel.target);
	}
	const name = docPr?.getAttribute('name') || undefined;
	const id = docPr?.getAttribute('id') || undefined;
	return {
		placement: isAnchor ? 'anchor' : 'inline',
		...(name ? { name } : {}),
		...(id ? { id } : {}),
		...(relId ? { relId } : {}),
		...(partName ? { partName } : {}),
		notice: CHART_NOTICE,
		issues,
	};
}

/** Every block that can hold a drawing: body, headers, footers, footnotes and endnotes. */
export function documentDrawingBlocks(model: DocumentModel): Block[] {
	return [
		...model.blocks,
		...(model.sections ?? []).flatMap((section) =>
			[section.headers, section.footers].flatMap((slots) =>
				Object.values(slots ?? {}).flatMap((content) => content?.blocks ?? []),
			),
		),
		...Object.values(model.footnoteSeparators ?? {}).flatMap((note) => note.blocks),
		...[...(model.footnotes ?? []), ...(model.endnotes ?? [])].flatMap((note) => note.blocks),
	];
}

function collectGroupCharts(children: readonly GroupShapeChild[], charts: DocxChart[]): void {
	for (const child of children) {
		if (child.chart) charts.push(child.chart);
		else if (child.shape.groupChildren) collectGroupCharts(child.shape.groupChildren, charts);
	}
}

/** Every chart in the given blocks, in document order. */
export function chartsIn(blocks: Block[]): DocxChart[] {
	const charts: DocxChart[] = [];
	forEachParagraph(blocks, (paragraph) => {
		for (const { image } of paragraph.runs) {
			if (image?.chart) charts.push(image.chart);
			if (image?.shape?.groupChildren) collectGroupCharts(image.shape.groupChildren, charts);
		}
	});
	return charts;
}

/** Whether `model` holds a chart anywhere a drawing can be (body, headers, footers, notes). */
export function hasDocxCharts(model: DocumentModel): boolean {
	return chartsIn(documentDrawingBlocks(model)).length > 0;
}

/**
 * How a load prepares charts for layout. `chart-engine.ts` registers its painter loader when a
 * program includes it (layout, the editor, the PDF export), so `loadDocx` of a document with a
 * chart loads the painter before the first layout there, and a program that only reads or edits
 * documents (automation, the embedded-document API) never downloads it. Shared through `globalThis`
 * like the painter, since each published entry is a bundle of its own.
 */
const chartLayout = sharedRecord('docx.chartLayout.v1', () => ({
	prepare: undefined as (() => Promise<void>) | undefined,
}));

/** Registers the painter loader `prepareDocxChartLayout` waits for. */
export function registerDocxChartPainterLoader(load: () => Promise<void>): void {
	chartLayout.prepare = load;
}

/** Loads the chart painter when this program lays documents out; otherwise nothing. */
export async function prepareDocxChartLayout(): Promise<void> {
	await chartLayout.prepare?.();
}

/** Whether `chart` can be edited: a classic chart part that loaded. */
export function isDocxChartEditable(chart: DocxChart | undefined): chart is DocxChart & {
	chartSpace: ChartSpace;
} {
	return (
		Boolean(chart?.chartSpace) &&
		!chart?.layoutId &&
		!chart?.chartEx &&
		chartIssuesLostOnWrite(chart?.issues ?? []).length === 0
	);
}

/** Whether `chart` is an extended chart whose part loaded and can be edited. */
export function isDocxChartExEditable(
	chart: DocxChart | undefined,
): chart is DocxChart & { chartExSpace: ChartExSpace } {
	return (
		!!chart?.chartExSpace &&
		chart.issues.every((issue) => issue.code === 'CHARTEX_FAMILY_NOT_DRAWN')
	);
}

/** The document theme's colour slots as a DrawingML colour scheme. */
export function themeCatalogColorScheme(theme: ThemeCatalog | undefined): ThemeColorScheme {
	const colors: ThemeColorScheme['colors'] = {};
	for (const [slot, value] of Object.entries(theme?.colors ?? {}) as [
		keyof ThemeColorScheme['colors'],
		string | undefined,
	][])
		if (value) colors[slot] = { kind: 'srgb', value: value.replace(/^#/, ''), transforms: [] };
	return { colors };
}
