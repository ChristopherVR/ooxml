import type { ChartSpace } from '../../chart/model';
import { NS, buildXml, children, first, parseXml } from '../../xml/index';
import type { ChartObject, PivotTable, Workbook } from '../model';
import { boolAttr } from '../read/xml-util';

const PIVOT_OPTIONS = '{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}';
// Excel writes the four roles in schema order, then the master switch.
const buttons = {
	filter: 'dropZoneFilter',
	axis: 'dropZoneCategories',
	value: 'dropZoneData',
	legend: 'dropZoneSeries',
} as const;
const visibility = new WeakMap<ChartSpace, ReadonlySet<PivotChartButton>>();

export type PivotChartButton = keyof typeof buttons;

export function pivotChartSource(space: Pick<ChartSpace, 'pivotSource'>):
	| {
			prefix: string;
			sheet: string;
			pivot: string;
	  }
	| undefined {
	const source = space.pivotSource?.name;
	if (!source?.startsWith('[')) return undefined;
	const bookEnd = source.indexOf(']');
	const separator = source.lastIndexOf('!');
	if (bookEnd < 0 || separator <= bookEnd + 1 || separator === source.length - 1) return undefined;
	return {
		prefix: source.slice(0, bookEnd + 1),
		sheet: source.slice(bookEnd + 1, separator),
		pivot: source.slice(separator + 1),
	};
}

export function chartUsesPivot(chart: ChartObject, sheetName: string, pivotName: string): boolean {
	const source = chart.chartSpace && pivotChartSource(chart.chartSpace);
	return source?.sheet === sheetName && source.pivot === pivotName;
}

export function pivotChartTable(
	workbook: Workbook,
	chart: ChartObject,
):
	| {
			sheet: number;
			pivot: PivotTable;
	  }
	| undefined {
	const source = chart.chartSpace && pivotChartSource(chart.chartSpace);
	if (!source) return undefined;
	const sheet = workbook.sheets.findIndex((entry) => entry.name === source.sheet);
	const pivot = workbook.sheets[sheet]?.pivotTables?.find((entry) => entry.name === source.pivot);
	return pivot ? { sheet, pivot } : undefined;
}

function pivotOptions(xml: string | undefined) {
	const doc = parseXml(xml ?? `<c:extLst xmlns:c="${NS.c}"/>`);
	const root = doc.documentElement;
	const ext = children(root, 'ext', NS.c).find(
		(entry) => entry.getAttribute('uri')?.toUpperCase() === PIVOT_OPTIONS,
	);
	return { doc, root, ext, options: first(ext, 'pivotOptions', NS.c14) };
}

export function pivotChartButtons(chart: ChartObject): ReadonlySet<PivotChartButton> {
	const space = chart.chartSpace;
	if (!space?.pivotSource) return new Set();
	const cached = visibility.get(space);
	if (cached) return cached;
	const { options } = pivotOptions(space.extLst);
	// Excel 16 omits disabled flags, and omits pivotOptions entirely when all are off.
	const on = (name: string) => boolAttr(first(options, name, NS.c14), 'val', false);
	const roles: PivotChartButton[] = ['filter', 'axis', 'legend', 'value'];
	const result = new Set(on('dropZonesVisible') ? roles.filter((role) => on(buttons[role])) : []);
	visibility.set(space, result);
	return result;
}

export function withoutPivotChartButtons(space: ChartSpace): void {
	if (!space.extLst) return;
	const { root, ext } = pivotOptions(space.extLst);
	if (!ext) return;
	root.removeChild(ext);
	if (children(root, 'ext', NS.c).length) space.extLst = buildXml(root);
	else delete space.extLst;
}

export function chartSpaceWithPivotButtons(
	space: ChartSpace,
	visible: boolean | ReadonlySet<PivotChartButton>,
): ChartSpace {
	const { doc, root, ext, options } = pivotOptions(space.extLst);
	const settings = options ?? doc.createElementNS(NS.c14, 'c14:pivotOptions');
	// Replace only the known switches. Preserve other children and extension metadata.
	const flags = [...Object.values(buttons), 'dropZonesVisible'];
	for (const name of flags)
		for (const flag of children(settings, name, NS.c14)) settings.removeChild(flag);
	const before = settings.firstChild;
	const add = (name: string, value: boolean) => {
		const element = doc.createElementNS(NS.c14, `c14:${name}`);
		element.setAttribute('val', value ? '1' : '0');
		settings.insertBefore(element, before);
	};
	for (const role of Object.keys(buttons) as PivotChartButton[])
		if (typeof visible === 'boolean' ? visible : visible.has(role)) add(buttons[role], true);
	add('dropZonesVisible', typeof visible === 'boolean' ? visible : visible.size > 0);
	const extension = ext ?? doc.createElementNS(NS.c, 'c:ext');
	if (!options) extension.appendChild(settings);
	if (!ext) {
		extension.setAttribute('uri', PIVOT_OPTIONS);
		root.appendChild(extension);
	}
	return { ...space, extLst: buildXml(root) };
}
