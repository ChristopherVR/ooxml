/**
 * The attributes that carry the look of a table through the clipboard (`ooxml-core/docx`
 * clipboard/table-data): written into a copy, read from a paste. `pasted-tables.ts` builds the
 * pasted table from what is read here.
 */
import {
	CELL_DATA,
	ROW_DATA,
	TABLE_DATA,
	parseClipboardData,
	readClipboardCell,
	readClipboardRow,
	readClipboardTable,
} from 'ooxml-core/docx';
import { MAX_TABLE_COLUMNS } from 'ooxml-core/docx/ui';
import type { DOMOutputSpec, Node } from 'prosemirror-model';

type Attrs = Node['attrs'];
type Specs = Record<string, (node: Node) => DOMOutputSpec>;

const json = (value: unknown): unknown =>
	typeof value === 'string' ? parseClipboardData(value) : undefined;
/** Without what is not there: attributes that are null, and what no reader accepted. */
const present = <T extends object>(value: T): Partial<T> =>
	Object.fromEntries(Object.entries(value).filter(([, each]) => each != null)) as Partial<T>;

/** What a table node says of itself, for the readers to check. */
export const tableData = (attrs: Attrs) =>
	present({
		style: attrs.tableStyleId,
		look: attrs.tableLook,
		layout: attrs.tableLayout,
		grid: json(attrs.grid),
		widthTwips: attrs.widthTwips,
		widthPercent: attrs.widthPercent,
		alignment: attrs.alignment,
		indentTwips: attrs.indentTwips,
		rightToLeft: attrs.rightToLeft,
		borders: json(attrs.borders),
		cellMargins: json(attrs.cellMargins),
		cellSpacing: attrs.cellSpacing,
		styled: present({
			alignment: attrs.styleAlignment,
			indentTwips: attrs.styleIndentTwips,
			cellMargins: json(attrs.inheritedCellMargins),
		}),
	});
export const cellData = (attrs: Attrs) =>
	present({
		widthTwips: attrs.widthTwips,
		widthPercent: attrs.widthPercent,
		verticalAlign: attrs.verticalAlign,
		textDirection: attrs.textDirection,
		shadingFill: attrs.directShadingFill,
		borders: json(attrs.directBorders),
		margins: json(attrs.margins),
		styled: present({
			verticalAlign: attrs.styleVerticalAlign,
			shadingFill: attrs.shadingFill,
			borders: json(attrs.borders),
			margins: json(attrs.styleMargins),
		}),
	});

/** The attributes a copied table, row and cell carry beside what they show. */
export function tableClipboardSpecs(base: Specs): Specs {
	const withData =
		(name: string, attribute: string, data: (attrs: Attrs) => unknown) => (node: Node) => {
			const [tag, attrs, ...content] = base[name]!(node) as unknown as [
				string,
				object,
				...unknown[],
			];
			return [
				tag,
				{ ...attrs, [attribute]: JSON.stringify(data(node.attrs) ?? {}) },
				...content,
			] as unknown as DOMOutputSpec;
		};
	return {
		table: withData('table', TABLE_DATA, tableData),
		tableRow: withData('tableRow', ROW_DATA, (attrs) => attrs.properties),
		tableCell: withData('tableCell', CELL_DATA, cellData),
	};
}

const text = (value: object | undefined) => (value ? JSON.stringify(value) : null);
const dataOf = (element: HTMLElement | string, name: string) =>
	typeof element === 'string' ? undefined : parseClipboardData(element.getAttribute(name));

/** The attributes of a pasted `<table>`, `<tr>` and cell; `settlePastedTables` completes them. */
export const tableFromDom = (element: HTMLElement | string) => {
	const data = readClipboardTable(dataOf(element, TABLE_DATA));
	return {
		tablePropertiesKnown: true,
		tableStyleId: data.style ?? '',
		tableLook: data.look ?? null,
		tableLayout: data.layout ?? null,
		grid: text(data.grid),
		widthTwips: data.widthTwips ?? null,
		widthPercent: data.widthPercent ?? null,
		alignment: data.alignment ?? null,
		indentTwips: data.indentTwips ?? null,
		rightToLeft: data.rightToLeft ?? null,
		borders: text(data.borders),
		cellMargins: text(data.cellMargins),
		cellSpacing: data.cellSpacing ?? 'none',
		styleAlignment: data.styled?.alignment ?? null,
		styleIndentTwips: data.styled?.indentTwips ?? null,
		inheritedCellMargins: text(data.styled?.cellMargins),
	};
};
export const rowFromDom = (element: HTMLElement | string) => {
	const data = readClipboardRow(dataOf(element, ROW_DATA));
	return {
		heightPx: data.heightTwips ? data.heightTwips / 15 : null,
		properties: Object.keys(data).length ? data : null,
	};
};
export const cellFromDom = (element: HTMLElement | string) => {
	const data = readClipboardCell(dataOf(element, CELL_DATA));
	const at = (name: string) => (typeof element === 'string' ? null : element.getAttribute(name));
	return {
		colspan: Math.min(MAX_TABLE_COLUMNS, spanOf(at('colspan') || 1)),
		rowspan: spanOf(at('rowspan')),
		widthTwips: data.widthTwips ?? null,
		widthPercent: data.widthPercent ?? null,
		verticalAlign: data.verticalAlign ?? null,
		textDirection: data.textDirection ?? null,
		directShadingFill: data.shadingFill ?? null,
		directBorders: text(data.borders),
		margins: text(data.margins),
		styleVerticalAlign: data.styled?.verticalAlign ?? null,
		shadingFill: data.styled?.shadingFill ?? null,
		borders: text(data.styled?.borders),
		styleMargins: text(data.styled?.margins),
	};
};

const MAX_ROW_SPAN = 32_767;
/** A span of rows or columns; `0` takes the rest of the rows. */
export const spanOf = (value: unknown): number => {
	if (value === '0') return MAX_ROW_SPAN;
	const span = Math.trunc(Number(value));
	return span > 1 ? Math.min(MAX_ROW_SPAN, span) : 1;
};
