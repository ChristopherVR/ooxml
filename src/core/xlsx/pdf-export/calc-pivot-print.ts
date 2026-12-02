import { RELATIONSHIP_TYPES } from '../../opc/index';
import { parseXml, type XmlElement } from '../../xml/index';
import { parseRange, rangeContains, type CellRange } from '../address';
import type { CellView, EdgeView } from '../layout/types';
import type { PivotTable, Worksheet } from '../model';
import { pivotGrid } from '../pivot/aggregate';
import { pivotRowFields } from '../pivot/axes';
import { subtotalFromItem } from '../pivot/subtotals';
import type { SourceIndex } from '../read/package';
import { att, boolAttr, decodeEscapes, numAttr, xChildren, xFirst } from '../read/xml-util';

interface PivotRow {
	kind: 'grand' | 'subtotal' | 'detail';
	groupStart: boolean;
}

interface PivotPrintLayout {
	range: CellRange;
	firstDataRow: number;
	firstDataCol: number;
	rows: PivotRow[];
	grandCol: number | undefined;
	rowFields: number;
	grouped: boolean;
	singleField: string | undefined;
	grandCaption: string;
	dataOnRows: boolean;
}

const FRAME: EdgeView = { widthPx: 8 / 3, style: 'solid', color: '#000000' };
const RULE: EdgeView = { ...FRAME, widthPx: 4 / 3 };
const TOTAL = 'Total Result';

const entries = (root: XmlElement, group: string, item: string): XmlElement[] => {
	const parent = xFirst(root, group);
	return parent ? xChildren(parent, item) : [];
};

function cachedLayout(
	source: SourceIndex,
	part: string,
	pivot?: PivotTable,
): PivotPrintLayout | undefined {
	const xml = source.text(part);
	if (!xml) return undefined;
	const { documentElement: root } = parseXml(xml);
	const location = xFirst(root, 'location');
	const range = parseRange(att(location, 'ref') ?? '');
	const firstDataRow = numAttr(location, 'firstDataRow');
	const firstDataCol = numAttr(location, 'firstDataCol');
	if (
		!range ||
		firstDataRow === undefined ||
		!Number.isInteger(firstDataRow) ||
		firstDataRow < 0 ||
		firstDataRow > range.end.row - range.start.row + 1 ||
		firstDataCol === undefined ||
		!Number.isInteger(firstDataCol) ||
		firstDataCol < 0 ||
		firstDataCol > range.end.col - range.start.col
	)
		return undefined;
	const fields = entries(root, 'rowFields', 'field');
	// Calc lays these compact cross-tabs out in separate row-label columns. The saved geometry
	// has only one label column, so leave its cached view intact.
	if (
		firstDataCol === 1 &&
		fields.length > 1 &&
		boolAttr(root, 'compact', true) &&
		entries(root, 'colFields', 'field').some((field) => (numAttr(field, 'x') ?? -1) >= 0)
	)
		return undefined;
	const fieldIndex = numAttr(fields[0], 'x');
	let singleField: string | undefined;
	if (fields.length === 1 && fieldIndex !== undefined && fieldIndex >= 0) {
		singleField = pivot?.rowField;
		if (!singleField) {
			const cache = source.targetOfType(part, RELATIONSHIP_TYPES.pivotCacheDefinition);
			const xml = cache && source.text(cache);
			const raw =
				xml &&
				att(
					entries(parseXml(xml).documentElement, 'cacheFields', 'cacheField')[fieldIndex],
					'name',
				);
			if (raw) singleField = decodeEscapes(raw);
		}
	}
	const cols = entries(root, 'colItems', 'i');
	const grand = cols.map((item, i) => (att(item, 't') === 'grand' ? i : -1)).filter((i) => i >= 0);
	const rows = entries(root, 'rowItems', 'i').map((item): PivotRow => {
		const type = att(item, 't');
		return {
			kind:
				type === 'grand'
					? 'grand'
					: type === 'default' || subtotalFromItem(type ?? null) !== undefined
						? 'subtotal'
						: 'detail',
			groupStart: (numAttr(item, 'r') ?? 0) === 0,
		};
	});
	return {
		range,
		firstDataRow,
		firstDataCol,
		rows,
		grandCol: grand.length === 1 ? grand[0]! + firstDataCol : undefined,
		rowFields: fields.length,
		grouped: rows.some(({ groupStart }) => !groupStart),
		singleField,
		grandCaption: decodeEscapes(att(root, 'grandTotalCaption') ?? TOTAL),
		dataOnRows: boolAttr(root, 'dataOnRows', false),
	};
}

function editedLayout(pivot: PivotTable): PivotPrintLayout | undefined {
	const grid = pivotGrid(pivot);
	const rowFields = pivotRowFields(pivot).length;
	const firstDataCol = grid.rowLabelColumns ?? 1;
	if (firstDataCol === 1 && rowFields > 1 && pivot.columnField) return undefined;
	const grand = grid.columnEntries?.findIndex(({ kind }) => kind === 'grand') ?? -1;
	const pageOffset = pivot.pageFilter ? 2 : 0;
	return {
		range: {
			start: {
				...pivot.location.start,
				row: pivot.location.start.row + pageOffset,
			},
			end: pivot.location.end,
		},
		firstDataRow: grid.firstDataRow - pageOffset,
		firstDataCol,
		rows: (grid.rowEntries ?? []).map((entry, i, rows): PivotRow => ({
			kind:
				entry.type === 'grand'
					? 'grand'
					: !entry.type || entry.type === 'blank'
						? 'detail'
						: 'subtotal',
			groupStart: entry.indices[0] !== rows[i - 1]?.indices[0],
		})),
		grandCol: grand < 0 ? undefined : grand + firstDataCol,
		rowFields,
		grouped: rowFields > 1,
		singleField: rowFields === 1 ? pivot.rowField : undefined,
		grandCaption: pivot.captions?.grandTotal ?? TOTAL,
		dataOnRows: pivot.valuesAxis === 'rows',
	};
}

/** Paint the cached report cells, including reports whose pivot cache cannot be refreshed. */
export function calcPivotPrint(
	sheet: Worksheet,
	source?: SourceIndex,
): ((row: number, col: number, view: CellView) => CellView) | undefined {
	const layouts: PivotPrintLayout[] = [];
	const modeled = sheet.pivotTables ?? [];
	const byPart = new Map(modeled.map((pivot) => [pivot.partName, pivot]));
	const loaded = new Set<PivotTable>();
	if (source && sheet.partName) {
		for (const rel of source.rels(sheet.partName).values()) {
			if (rel.type !== RELATIONSHIP_TYPES.pivotTable) continue;
			const part = source.target(sheet.partName, rel);
			if (!part) continue;
			const pivot = byPart.get(part);
			if (pivot?.dirty || (!pivot && sheet.preserved.get('source:pivotTables')?.includes(part)))
				continue;
			try {
				const layout = cachedLayout(source, part, pivot);
				if (layout) {
					layouts.push(layout);
					if (pivot) loaded.add(pivot);
				}
			} catch {
				// A malformed preserved definition cannot supply print styling.
			}
		}
	}
	for (const pivot of modeled) {
		if (loaded.has(pivot)) continue;
		const layout = editedLayout(pivot);
		if (layout) layouts.push(layout);
	}
	if (!layouts.length) return undefined;
	return (row, col, view) => {
		const pivot = layouts.find(({ range }) => rangeContains(range, { row, col }));
		return pivot ? pivotCell(pivot, row, col, view) : view;
	};
}

function pivotCell(pivot: PivotPrintLayout, row: number, col: number, view: CellView): CellView {
	const { range, firstDataRow, firstDataCol, rows } = pivot;
	const r = row - range.start.row;
	const c = col - range.start.col;
	const item = rows[r - firstDataRow];
	const grandRow = item?.kind === 'grand';
	const subtotal = item?.kind === 'subtotal';
	const grandCol = c === pivot.grandCol;
	const header = r === firstDataRow - 1;
	const rowLabel = c < firstDataCol;
	const alignLabel = item && rowLabel && (pivot.rowFields === 1 || pivot.grouped);
	const groupLabel = alignLabel && c === 0 && pivot.grouped && Boolean(view.text);
	const boundary =
		r === firstDataRow || grandRow || subtotal || (pivot.rowFields > 1 && item?.groupStart);
	const bold = grandRow || subtotal || (grandCol && Boolean(item));
	const text =
		(grandRow && !pivot.dataOnRows && rowLabel && c === 0 && view.text) ||
		(header && grandCol && view.text)
			? pivot.grandCaption
			: header && c === 0 && pivot.singleField && view.text
				? pivot.singleField
				: subtotal && rowLabel
					? view.text.replace(/ Total$/, ' Result')
					: view.text;
	return {
		...view,
		text,
		font: bold ? { ...view.font, bold: true } : view.font,
		hAlign: alignLabel ? 'left' : view.hAlign,
		indentPx: alignLabel ? (groupLabel && !grandRow && !subtotal ? 13 : 0) : view.indentPx,
		borders: {
			...view.borders,
			...(r === 0 ? { top: FRAME } : boundary || header ? { top: RULE } : {}),
			...(row === range.end.row ? { bottom: FRAME } : {}),
			...(c === 0
				? { left: FRAME }
				: c === firstDataCol || grandCol || (rowLabel && !grandRow && !subtotal)
					? { left: RULE }
					: {}),
			...(col === range.end.col ? { right: FRAME } : {}),
		},
	};
}
