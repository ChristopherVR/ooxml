// Boxes set side by side in a line of text (`display: inline-block`), such as the columns of a
// mail that stack on a phone, as a row that wraps. A lone box, and boxes that hold only text and
// have no width (buttons), stay in the text.

import type { BoxState, TextState } from './computed-style';
import type { EmailBlock, EmailBoxStyle, EmailTableCell } from './html-blocks';
import {
	boxRow,
	boxStyle,
	contentWidth,
	horizontalFrame,
	spacing,
	type FlowContext,
} from './html-flow-style';
import { EMAIL_TABLE_LIMITS, emailTable, type BlocksOf } from './html-table';
import type { HtmlElement } from './html-tree';

/** An element with its computed style. */
export interface StyledElement {
	node: HtmlElement;
	text: TextState;
	box: BoxState;
}

/** Whether the element is a box in a line of text. */
export const isInlineBox = ({ node, box }: StyledElement) =>
	(box.display === 'inline-block' || box.display === 'inline-table') &&
	!box.float &&
	node.name !== 'img' &&
	node.name !== 'svg';

/** Whether a box holds more than one line of text. */
const stacked = ({ children }: HtmlElement) =>
	children.some(
		(child) =>
			typeof child !== 'string' && /^(?:div|p|table|h[1-6]|[uo]l|br|center)$/.test(child.name),
	);

/** The cell of one box: a box of its own height in it, or its table. */
function cellOf({ node, text, box }: StyledElement, context: FlowContext, blocksOf: BlocksOf) {
	const { width, maxWidth = 0 } = box;
	const cell: EmailTableCell = {
		blocks: [],
		colSpan: 1,
		style: {},
		valign: box.valign ?? 'bottom',
	};
	// A share of the line is the cell's to take; the box then fills its cell.
	if (width && 'percent' in width) cell.style.width = width;
	if (node.name === 'table') {
		const full: BoxState = cell.style.width ? { ...box, width: { percent: 100 } } : box;
		cell.blocks.push(emailTable(node, text, full, context, blocksOf));
		if (maxWidth) cell.style.maxWidth = maxWidth;
		return cell;
	}
	const { width: _width, maxWidth: _maxWidth, align: _align, ...style } = boxStyle(box, text) ?? {};
	const own: EmailBoxStyle = style;
	if (maxWidth) cell.style.maxWidth = contentWidth(box, maxWidth) + horizontalFrame(style);
	if (width && 'pt' in width)
		own.width = { pt: contentWidth(box, Math.min(width.pt, maxWidth || Infinity)) };
	const blocks = blocksOf(node.children, text, context);
	cell.blocks.push({ kind: 'box', blocks, style: own, ...spacing(box) });
	return cell;
}

/** The boxes as a wrapping row, or `undefined` when they are better left in the text. */
export function inlineColumns(
	items: readonly StyledElement[],
	{ gap, beside }: { gap: number; beside: boolean },
	text: TextState,
	context: FlowContext,
	blocksOf: BlocksOf,
): EmailBlock | undefined {
	if (
		items.length < 2 ||
		context.tables >= EMAIL_TABLE_LIMITS.maxDepth ||
		context.cells + items.length > EMAIL_TABLE_LIMITS.maxCells ||
		!items.some(
			({ node, box }) =>
				node.name === 'table' || stacked(node) || (!beside && (box.width ?? box.maxWidth)),
		)
	)
		return undefined;
	context.cells += items.length;
	context.tables++;
	try {
		const cells = items.map((item) => cellOf(item, context, blocksOf));
		return boxRow(cells, { gap, rowGap: 0, wrap: 'down' }, text.align, text);
	} finally {
		context.tables--;
	}
}
