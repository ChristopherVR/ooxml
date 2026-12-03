import type JSZip from 'jszip';
import { parseXml, type XmlElement } from '../../xml/index';
import type { ChartSpace } from '../model';
import type { ChartDataSource } from '../model-series';
import { parseChartFormulaRange, rangeCellAddress } from './cellref';
import { childNamed, childrenNamed, worksheetData } from './sheet-cells';
import { openEmbeddedPackage, worksheetPathsByName } from './writer';

function categoryCell(source: ChartDataSource | undefined) {
	if (source?.kind !== 'numRef' || !source.formula || !source.cache) return undefined;
	const range = parseChartFormulaRange(source.formula);
	if (!range || /[\[\]:]/u.test(range.sheetName)) return undefined;
	const cache = source.cache;
	const count = cache.pointCount ?? cache.points.length;
	const cellAt = rangeCellAddress(range, count);
	if (!cellAt) return undefined;
	const point = cache.points.findIndex(
		({ value }) => value.trim() && Number.isFinite(Number(value)),
	);
	if (point < 0) return undefined;
	const index = cache.points[point]?.index ?? point;
	return index >= 0 && index < count
		? { sheet: range.sheetName.toLowerCase(), address: cellAt(index) }
		: undefined;
}

async function workbookStyles(zip: JSZip) {
	const stylesXml = await zip.file('xl/styles.xml')?.async('string');
	const root = stylesXml
		? (parseXml(stylesXml, { label: 'Workbook styles' }).documentElement ?? undefined)
		: undefined;
	const cellStyles = childrenNamed(childNamed(root, 'cellXfs'), 'xf');
	const namedStyles = childrenNamed(childNamed(root, 'cellStyleXfs'), 'xf');
	const customFormats = new Map(
		childrenNamed(childNamed(root, 'numFmts'), 'numFmt').map((fmt) => [
			fmt.getAttribute('numFmtId'),
			fmt.getAttribute('formatCode'),
		]),
	);
	return (cell: XmlElement): { id: number; code?: string } | undefined => {
		const style = cellStyles[Number(cell.getAttribute('s') ?? '0')];
		const named = namedStyles[Number(style?.getAttribute('xfId') ?? '0')];
		const direct = style?.getAttribute('applyNumberFormat');
		const id =
			(direct === '0' || direct === 'false' ? undefined : style?.getAttribute('numFmtId')) ||
			named?.getAttribute('numFmtId');
		if (!id || !/^\d+$/u.test(id)) return undefined;
		const code = customFormats.get(id);
		return { id: Number(id), ...(code ? { code } : {}) };
	};
}

/** Resolve date-axis formats from their linked numeric categories without editing the chart part. */
export async function readDateAxisSourceFormats(
	space: ChartSpace,
	read: () => Promise<Uint8Array | undefined>,
): Promise<void> {
	const { axes, groups } = space.plotArea;
	const linked = axes.filter((axis) => axis.kind === 'date' && axis.numberFormat?.sourceLinked);
	if (!linked.length) return;
	const bytes = await read();
	if (!bytes) return;
	const zip = await openEmbeddedPackage(bytes);
	const [paths, cellFormat] = await Promise.all([worksheetPathsByName(zip), workbookStyles(zip)]);
	const sheets = new Map<string, XmlElement | undefined>();
	for (const axis of linked) {
		const id = axis.id;
		if (id === undefined) continue;
		const cellRef = groups
			.filter((group) => group.axisIds.includes(id))
			.flatMap((group) => group.series)
			.map((series) => categoryCell(series.categories))
			.find((cell) => cell !== undefined);
		const path = cellRef && paths.get(cellRef.sheet);
		if (!cellRef || !path) continue;
		if (!sheets.has(path)) {
			const xml = await zip.file(path)?.async('string');
			sheets.set(
				path,
				xml ? worksheetData(parseXml(xml, { label: 'Chart worksheet' })) : undefined,
			);
		}
		const data = sheets.get(path);
		for (const row of childrenNamed(data, 'row')) {
			const cell = childrenNamed(row, 'c').find(
				(item) => item.getAttribute('r') === cellRef.address,
			);
			if (!cell) continue;
			const format = cellFormat(cell);
			if (format) axis.dateAxisSourceFormat = format;
			break;
		}
	}
}
