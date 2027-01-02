// A flex container of a mail body (`display: flex`, in a row) as a one-row table: each item a
// cell with its own background, borders, padding and width (`flex-basis` or `width`) and
// `align-items` as its vertical alignment. The layout, which knows how many fit on a line, sets
// their gap and the room `justify-content` or `flex-grow` shares. A column direction is left to
// the block flow.

import { computeStyle, type BoxState, type TextState } from './computed-style';
import { cssLength, cssTokens, cssWidth, type CssWidth } from './css-values';
import type { EmailBlock, EmailBoxRow, EmailTableCell } from './html-blocks';
import { boxRow, boxStyle, contentWidth, spacing, type FlowContext } from './html-flow-style';
import { elementDeclarations, type Declarations } from './html-style';
import { EMAIL_TABLE_LIMITS, type BlocksOf } from './html-table';
import type { HtmlNode } from './html-tree';

/** The value of the last declaration of `name`, lower case. */
export const last = (declarations: Declarations, name: string) => {
	for (let index = declarations.length - 1; index >= 0; index--)
		if (declarations[index]![0] === name) return declarations[index]![1].trim().toLowerCase();
	return undefined;
};

interface FlexItem {
	grow: number;
	basis?: CssWidth;
	/** The basis is 0 (`flex: 1`): on a line of its own the item takes only what it must. */
	zero?: boolean;
}

/** `flex`, `flex-grow` and `flex-basis` of an item, in cascade order. */
function flexItem(declarations: Declarations, size: number): FlexItem {
	const item: FlexItem = { grow: 0 };
	for (const [name, raw] of declarations) {
		const value = raw.trim().toLowerCase();
		if (name === 'flex-grow') item.grow = Math.max(0, Number(value) || 0);
		else if (name === 'flex-basis') {
			const basis = cssWidth(value, size);
			if (basis) item.basis = basis;
			else delete item.basis;
		} else if (name === 'flex') {
			const tokens = cssTokens(value);
			item.grow = value === 'auto' ? 1 : Math.max(0, Number(tokens[0]) || 0);
			const basis = tokens.length > 1 ? cssWidth(tokens.at(-1), size) : undefined;
			if (basis) item.basis = basis;
			else delete item.basis;
			item.zero = !basis && /^[\d.]/.test(value) && !/(?:auto|content)$/.test(value);
		}
	}
	return item;
}

export const VALIGN: Readonly<Record<string, EmailTableCell['valign']>> = {
	center: 'middle',
	'flex-end': 'bottom',
	end: 'bottom',
	baseline: 'top',
};

/** `gap`, `row-gap` and `column-gap` in points. */
export function gaps(declarations: Declarations, size: number): { gap: number; rowGap: number } {
	let gap = 0;
	let rowGap = 0;
	for (const [name, value] of declarations) {
		const property = /^(?:grid-)?(row-|column-)?gap$/.exec(name);
		if (!property) continue;
		const tokens = cssTokens(value);
		const points = (token: string | undefined, before: number) =>
			Math.min(Math.max(cssLength(token, size) ?? before, 0), 200);
		if (property[1] !== 'column-') rowGap = points(tokens[0], rowGap);
		if (property[1] !== 'row-')
			gap = points(property[1] ? tokens[0] : (tokens[1] ?? tokens[0]), gap);
	}
	return { gap, rowGap };
}

/** The block of a flex container laid out in a row, or `undefined` to flow it as blocks. */
export function flexBlock(
	node: Extract<HtmlNode, object>,
	text: TextState,
	container: BoxState,
	context: FlowContext,
	blocksOf: BlocksOf,
): EmailBlock | undefined {
	const declarations = elementDeclarations(node, context.sheet);
	const flow = cssTokens(last(declarations, 'flex-flow') ?? '');
	const direction =
		last(declarations, 'flex-direction') ?? flow.find((t) => t.includes('row')) ?? '';
	if (direction.startsWith('column')) return undefined;
	const wrapping = last(declarations, 'flex-wrap') ?? flow.find((t) => t.includes('wrap'));
	const wraps = /^wrap(?:-reverse)?$/.test(wrapping ?? '');
	if (context.tables >= EMAIL_TABLE_LIMITS.maxDepth || context.cells >= EMAIL_TABLE_LIMITS.maxCells)
		return undefined;
	const justify = last(declarations, 'justify-content') ?? '';
	const alignItems = last(declarations, 'align-items') ?? '';
	const { gap, rowGap } = gaps(declarations, text.size);
	const boxes: EmailBoxRow = { gap, rowGap };
	const spread = /^space-(between|around|evenly)$/.exec(justify)?.[1];
	if (spread) boxes.spread = spread as NonNullable<EmailBoxRow['spread']>;
	if (wraps) boxes.wrap = wrapping === 'wrap' ? 'down' : 'up';
	const most = wraps
		? Infinity
		: EMAIL_TABLE_LIMITS[gap || spread ? 'maxSpacedColumns' : 'maxColumns'] - 1;
	const cells: EmailTableCell[] = [];
	let loose: HtmlNode[] = [];
	const addLoose = () => {
		if (loose.some((part) => typeof part !== 'string' || part.trim()))
			cells.push({
				blocks: blocksOf(loose, text, context),
				colSpan: 1,
				style: {},
				valign: 'top',
			});
		loose = [];
	};
	context.tables++;
	try {
		for (const child of node.children) {
			if (typeof child === 'string') {
				loose.push(child);
				continue;
			}
			addLoose();
			const own = elementDeclarations(child, context.sheet);
			const styled = computeStyle(own, text);
			if (styled.box.hidden) continue;
			if (cells.length >= most || context.cells >= EMAIL_TABLE_LIMITS.maxCells) {
				// Past the bounds, the rest joins the last item.
				cells.at(-1)?.blocks.push(...blocksOf([child], text, context));
				continue;
			}
			context.cells++;
			const item = flexItem(own, styled.text.size);
			const self = last(own, 'align-self');
			const valign = VALIGN[self && self !== 'auto' ? self : alignItems] ?? 'top';
			if (child.name === 'img' || child.name === 'table') {
				cells.push({
					blocks: blocksOf([child], text, context),
					colSpan: 1,
					style: {},
					valign,
				});
				continue;
			}
			const childText = { ...styled.text };
			if (child.name === 'a' && child.attrs.get('href')) childText.href = child.attrs.get('href')!;
			const style = boxStyle(styled.box, childText) ?? {};
			const box = styled.box;
			const width = wraps && item.zero ? { pt: 0 } : (item.basis ?? box.width);
			const least = cssLength(last(own, 'min-width'), styled.text.size) ?? 0;
			cells.push({
				blocks: blocksOf(child.children, childText, context),
				colSpan: 1,
				style: {
					...(style.background && { background: style.background }),
					...(style.backgroundImage && { backgroundImage: style.backgroundImage }),
					...(style.borders && { borders: style.borders }),
					...(style.padding && { padding: style.padding }),
					...(width && {
						width: 'pt' in width ? { pt: contentWidth(box, Math.max(width.pt, least)) } : width,
					}),
					...(wraps && box.maxWidth && { maxWidth: contentWidth(box, box.maxWidth) }),
				},
				valign,
				...(box.height && { height: box.height }),
				...(item.grow > 0 && { grow: Math.min(item.grow, 1000) }),
			});
		}
		addLoose();
	} finally {
		context.tables--;
	}
	const row = boxRow(cells, boxes, justify, text);
	const outer = boxStyle(container, text);
	if (!outer) return { ...row, ...spacing(container) };
	return { kind: 'box', blocks: [row], style: outer, ...spacing(container) };
}
