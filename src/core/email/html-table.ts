// An HTML table of a mail body as a table block: rows (from `tbody`, `thead`, `tfoot` or the
// table itself), cells with their spans, widths, padding (`cellpadding`), borders (`border`),
// backgrounds and vertical alignment. Hostile tables are bounded: rows, columns, spans, cells in
// all and nesting depth; past a bound the content is kept as plain blocks.

import { computeStyle, type BoxState, type TextState } from './computed-style';
import { cssLength } from './css-values';
import type { EmailBlock, EmailTableCell, EmailTableRow } from './html-blocks';
import { boxStyle, spacing, type FlowContext } from './html-flow-style';
import { elementDeclarations, type Declarations } from './html-style';
import type { HtmlElement, HtmlNode } from './html-tree';
import { htmlSpan } from '../text/html-table-grid';

export const EMAIL_TABLE_LIMITS = {
	maxRows: 5000,
	maxColumns: 100,
	/** Boxes in a line with an empty cell between them and one at each end. */
	maxSpacedColumns: 50,
	maxCells: 50_000,
	maxDepth: 12,
} as const;

export type BlocksOf = (
	nodes: readonly HtmlNode[],
	text: TextState,
	context: FlowContext,
) => EmailBlock[];

const ROW_GROUPS = new Set(['tbody', 'thead', 'tfoot']);
const CELLS = new Set(['td', 'th']);
const blank = (node: HtmlNode) => typeof node === 'string' && !node.trim();

interface RowSource {
	row?: HtmlElement;
	group: number;
	nodes: HtmlNode[];
}

/** The rows of a table, a run of loose cells or content forming a row of its own. */
function rowSources(table: HtmlElement): { rows: RowSource[]; caption: HtmlNode[] } {
	const rows: RowSource[] = [];
	const caption: HtmlNode[] = [];
	let loose: RowSource | undefined;
	let group = 0;
	const add = (node: HtmlNode) => {
		if (blank(node)) return;
		if (typeof node !== 'string' && node.name === 'tr') {
			loose = undefined;
			rows.push({ row: node, nodes: node.children, group });
		} else if (typeof node !== 'string' && (node.name === 'colgroup' || node.name === 'col')) {
			// Column elements carry no content.
		} else {
			if (!loose) rows.push((loose = { nodes: [], group }));
			loose.nodes.push(node);
		}
	};
	for (const child of table.children) {
		if (typeof child !== 'string' && ROW_GROUPS.has(child.name)) {
			loose = undefined;
			group++;
			for (const grand of child.children) add(grand);
			group++;
			loose = undefined;
		} else if (typeof child !== 'string' && child.name === 'caption') caption.push(child);
		else add(child);
	}
	return { rows, caption };
}

/** The table block of `node`, or its content as plain blocks past a bound. */
export function emailTable(
	node: HtmlElement,
	text: TextState,
	box: BoxState,
	context: FlowContext,
	blocksOf: BlocksOf,
): EmailBlock {
	const { rows: sources, caption } = rowSources(node);
	const flat = (): EmailBlock => ({
		kind: 'box',
		blocks: blocksOf(node.children, text, context),
		style: {},
	});
	if (
		context.tables >= EMAIL_TABLE_LIMITS.maxDepth ||
		context.cells >= EMAIL_TABLE_LIMITS.maxCells
	) {
		context.simplified.add('Tables nested too deep or too large are printed as plain text.');
		return flat();
	}
	context.tables++;
	try {
		const cellExtra: Declarations = [];
		const padding = Number(node.attrs.get('cellpadding') ?? '1');
		if (Number.isFinite(padding) && padding >= 0)
			cellExtra.push(['padding', `${Math.min(padding, 200)}px`]);
		if (Number(node.attrs.get('border') ?? '0') > 0)
			cellExtra.push(['border', '1px inset #808080']);
		const spacingAttr = cssLength(node.attrs.get('cellspacing') ?? '2') ?? 1.5;
		const rows: EmailTableRow[] = [];
		const groups: number[] = [];
		for (const source of sources.slice(0, EMAIL_TABLE_LIMITS.maxRows)) {
			const row = tableRow(source, text, cellExtra, context, blocksOf);
			if (row) {
				rows.push(row);
				groups.push(source.group);
			}
		}
		let end = rows.length;
		for (let index = rows.length - 1; index >= 0; index--) {
			if (groups[index] !== groups[index + 1]) end = index + 1;
			for (const cell of rows[index]!.cells) {
				if (cell.rowSpan === undefined) continue;
				const count = Math.min(cell.rowSpan || end - index, end - index);
				if (count > 1) cell.rowSpan = count;
				else delete cell.rowSpan;
			}
		}
		if (sources.length > EMAIL_TABLE_LIMITS.maxRows)
			context.simplified.add(`Rows past ${EMAIL_TABLE_LIMITS.maxRows} in a table are not printed.`);
		const table: EmailBlock = {
			kind: 'table',
			rows,
			style: boxStyle(box, text) ?? {},
			cellSpacing: box.collapse ? 0 : Math.min(Math.max(spacingAttr, 0), 50),
			collapse: box.collapse,
			...(text.direction === 'rtl' && { rtl: true }),
			...spacing(box),
		};
		if (text.direction === 'rtl') table.style.align ??= 'right';
		if (!caption.length) return table;
		return { kind: 'box', blocks: [...blocksOf(caption, text, context), table], style: {} };
	} finally {
		context.tables--;
	}
}

function tableRow(
	source: RowSource,
	text: TextState,
	cellExtra: Declarations,
	context: FlowContext,
	blocksOf: BlocksOf,
): EmailTableRow | undefined {
	let rowText = text;
	let rowBox: BoxState | undefined;
	if (source.row) {
		const styled = computeStyle(elementDeclarations(source.row, context.sheet), text);
		if (styled.box.hidden) return undefined;
		rowText = styled.text;
		rowBox = styled.box;
	}
	const extra: Declarations = [...cellExtra];
	if (rowBox?.valign) extra.push(['vertical-align', rowBox.valign]);
	const cells: EmailTableCell[] = [];
	let loose: HtmlNode[] = [];
	const addLoose = () => {
		if (loose.some((node) => !blank(node)))
			cells.push({
				blocks: blocksOf(loose, rowText, context),
				colSpan: 1,
				style: {},
				valign: 'middle',
			});
		loose = [];
	};
	for (const node of source.nodes) {
		if (typeof node === 'string' || !CELLS.has(node.name)) {
			loose.push(node);
			continue;
		}
		addLoose();
		if (context.cells >= EMAIL_TABLE_LIMITS.maxCells) {
			context.simplified.add('Tables nested too deep or too large are printed as plain text.');
			break;
		}
		const { text: cellText, box } = computeStyle(
			elementDeclarations(node, context.sheet, extra),
			rowText,
		);
		if (box.hidden) continue;
		context.cells++;
		const span = htmlSpan(node.attrs.get('colspan'), EMAIL_TABLE_LIMITS.maxColumns);
		const rowSpan = htmlSpan(node.attrs.get('rowspan'), EMAIL_TABLE_LIMITS.maxRows, true);
		const style = boxStyle(box, cellText) ?? {};
		const cell: EmailTableCell = {
			blocks: blocksOf(node.children, cellText, context),
			colSpan: span,
			...(rowSpan !== 1 && { rowSpan }),
			style: {
				...(style.background && { background: style.background }),
				...(style.backgroundImage && { backgroundImage: style.backgroundImage }),
				...(style.borders && { borders: style.borders }),
				...(style.padding && { padding: style.padding }),
				...(style.width && { width: style.width }),
			},
			valign: box.valign ?? 'middle',
			...(box.height && { height: box.height }),
		};
		const last = cells.at(-1);
		if (cells.length >= EMAIL_TABLE_LIMITS.maxColumns && last) last.blocks.push(...cell.blocks);
		else cells.push(cell);
	}
	addLoose();
	if (!cells.length && !source.row) return undefined;
	return {
		cells,
		...(rowBox?.background && { background: rowBox.background }),
		...(rowBox?.height && { height: rowBox.height }),
	};
}
