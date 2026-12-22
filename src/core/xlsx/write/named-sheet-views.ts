import { buildXml, children, first, NS, parseXml } from '../../xml/index';
import { formatRange } from '../address';
import type { DifferentialStyle, NamedSheetView, SheetViewFilter, Worksheet } from '../model';
import { NAMED_SHEET_VIEWS_NS as VIEWS, NAMED_SHEET_VIEW_REL } from '../read/named-sheet-views';
import { relativeTarget } from './drawing';
import { filterColumnXml } from './filter-columns';
import type { RelationshipSet } from './package-writer';
import type { SaveContext } from './sheet-parts';
import type { StyleWriter } from './styles';
import { tableFilterBounds } from '../slicer/table-filter';
import { liveViewFilters } from '../view-regions';
import { attrs, XML_HEADER, xstring } from './xml-out';

const TYPE = 'application/vnd.ms-excel.namedsheetviews+xml';

/** A format as a view holds it: the content of a dxf in an element of the view's namespace. */
const viewDxf = (style: DifferentialStyle, styles: StyleWriter): string =>
	styles
		.dxfMarkup(style)
		.replace(/^<dxf\b/, '<nsv:dxf')
		.replace(/<\/dxf>$/, '</nsv:dxf>');

function filterXml(filter: SheetViewFilter, sheet: Worksheet, styles: StyleWriter) {
	const table =
		filter.tableId === undefined
			? undefined
			: sheet.tables.find((table) => table.id === filter.tableId);
	if (filter.tableId !== undefined && !table) return '';
	const attributes = attrs({
		filterId: (table ? table.filterUid : sheet.autoFilter?.uid) ?? filter.id,
		tableId: filter.tableId ?? 0,
		ref: filter.range ? formatRange(filter.range) : undefined,
	});
	const columns = filter.columns
		.map(({ sourceXml: _source, ...column }) => {
			const xml = filterColumnXml(column, styles);
			if (!xml) return '';
			// CT_FilterColumn's container is in the view namespace. Its children
			// are in SpreadsheetML, exactly as for a normal AutoFilter.
			const criteria = xml
				.replace(/^<filterColumn\b/, '<nsv:filter')
				.replace(/<\/filterColumn>$/, '</nsv:filter>');
			const identity = attrs({ colId: column.offset, id: table?.columns[column.offset]?.uid });
			// A colour filter carries its format, which is read in place of the dxfId's.
			const format = column.color?.style ? viewDxf(column.color.style, styles) : '';
			return `<nsv:columnFilter${identity}>${format}${criteria}</nsv:columnFilter>`;
		})
		.join('');
	let sort = '';
	const range = table ? tableFilterBounds(table) : filter.range;
	if (filter.sort?.levels.length && range && range.start.row < range.end.row) {
		const rules = filter.sort.levels
			.map((level) => {
				const col = range.start.col + level.offset;
				const ref = formatRange({
					start: { col, row: range.start.row + 1 },
					end: { col, row: range.end.row },
				});
				const key = attrs({ colId: level.offset, id: table?.columns[level.offset]?.uid });
				// MS-XLSX 2.6.213: a colour level carries its format, which replaces the dxfId's.
				const condition = attrs({
					descending: level.descending,
					sortBy: level.sortBy,
					ref,
					customList: xstring(level.customList),
					dxfId: level.style && styles.dxfId(level.style),
					iconSet: level.iconSet,
					iconId: level.iconId,
				});
				const format = level.style ? viewDxf(level.style, styles) : '';
				return `<nsv:sortRule${key}>${format}<nsv:sortCondition${condition}/></nsv:sortRule>`;
			})
			.join('');
		const options = attrs({ caseSensitive: filter.sort.caseSensitive });
		sort = `<nsv:sortRules${options}>${rules}</nsv:sortRules>`;
	}
	return `<nsv:nsvFilter${attributes}>${columns}${sort}</nsv:nsvFilter>`;
}

function viewNode(view: NamedSheetView, sheet: Worksheet, styles: StyleWriter) {
	const filters = view.filters && liveViewFilters(sheet, view.filters);
	// The XML as read still names a table or AutoFilter that is gone.
	if (view.sourceXml && filters === view.filters) {
		const root = parseXml(view.sourceXml).documentElement;
		if (
			root.namespaceURI !== VIEWS ||
			root.localName !== 'namedSheetView' ||
			root.getAttribute('id') !== view.id
		)
			throw new Error('Invalid named sheet view.');
		root.setAttribute('name', view.name);
		return root;
	}
	const body = (filters ?? []).map((filter) => filterXml(filter, sheet, styles)).join('');
	const attributes = attrs({ id: view.id, name: view.name });
	return parseXml(
		`<nsv:namedSheetView xmlns:nsv="${VIEWS}" xmlns="${NS.x}"${attributes}>${body}</nsv:namedSheetView>`,
	).documentElement;
}

/** The unchanged part is carried by writeWorksheet. On edits keep the root
 * attributes, extension list and unmodeled views from the source. */
export function writeNamedSheetViews(
	ctx: SaveContext,
	sheet: Worksheet,
	owner: string,
	rels: RelationshipSet,
): void {
	const views = sheet.namedSheetViews;
	if (!sheet.namedViewsChanged || !views?.length) return;
	const old = sheet.partName && ctx.source?.targetOfType(sheet.partName, NAMED_SHEET_VIEW_REL);
	const sourceXml = old && ctx.source?.text(old);
	const doc = parseXml(sourceXml || `<namedSheetViews xmlns="${VIEWS}"/>`);
	const root = doc.documentElement;
	if (root.localName !== 'namedSheetViews' || root.namespaceURI !== VIEWS)
		throw new Error('Invalid named sheet view part.');
	for (const node of children(root, 'namedSheetView', VIEWS)) root.removeChild(node);
	const before = first(root, 'extLst', VIEWS) ?? null;
	for (const view of views)
		root.insertBefore(doc.importNode(viewNode(view, sheet, ctx.styles), true), before);
	const part =
		old && !ctx.writer.has(old)
			? old
			: ctx.writer.uniqueName((n) => `xl/namedSheetViews/namedSheetView${n}.xml`, ctx.reserved);
	ctx.writer.add(part, XML_HEADER + buildXml(root), TYPE);
	rels.add(NAMED_SHEET_VIEW_REL, relativeTarget(owner, part));
}
