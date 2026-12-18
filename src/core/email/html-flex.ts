// A flex container of a mail body (`display: flex`, in a row) as a one-row table: each item a
// cell with its own background, borders, padding and width (`width` or `flex-basis`), the gap as
// empty cells between them, `align-items` as the cells' vertical alignment and `justify-content`
// or `flex-grow` deciding whether the row fills its column. A column direction is left to the
// block flow, and a wrapping row is printed on one line.

import { computeStyle, type BoxState, type TextState } from './computed-style';
import { cssLength, cssTokens, cssWidth, type CssWidth } from './css-values';
import type { EmailBlock, EmailTableCell } from './html-blocks';
import { boxStyle, spacing, type FlowContext } from './html-flow-style';
import { elementDeclarations, type Declarations } from './html-style';
import { EMAIL_TABLE_LIMITS } from './html-table';
import type { HtmlNode } from './html-tree';

type BlocksOf = (nodes: readonly HtmlNode[], text: TextState, context: FlowContext) => EmailBlock[];

/** The value of the last declaration of `name`, lower case. */
const last = (declarations: Declarations, name: string) => {
	for (let index = declarations.length - 1; index >= 0; index--)
		if (declarations[index]![0] === name) return declarations[index]![1].trim().toLowerCase();
	return undefined;
};

interface FlexItem {
	grow: number;
	basis?: CssWidth;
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
		}
	}
	return item;
}

const VALIGN: Readonly<Record<string, EmailTableCell['valign']>> = {
	center: 'middle',
	'flex-end': 'bottom',
	end: 'bottom',
	baseline: 'top',
};

/** The block of a flex container laid out in a row, or `undefined` to flow it as blocks. */
export function flexBlock(
	node: Extract<HtmlNode, object>,
	text: TextState,
	box: BoxState,
	context: FlowContext,
	blocksOf: BlocksOf,
): EmailBlock | undefined {
	const declarations = elementDeclarations(node, context.sheet);
	const flow = cssTokens(last(declarations, 'flex-flow') ?? '');
	const direction =
		last(declarations, 'flex-direction') ?? flow.find((t) => t.includes('row')) ?? '';
	if (direction.startsWith('column')) return undefined;
	if ((last(declarations, 'flex-wrap') ?? flow.join(' ')).includes('wrap'))
		context.simplified.add('Flex rows are printed on one line.');
	if (context.tables >= EMAIL_TABLE_LIMITS.maxDepth || context.cells >= EMAIL_TABLE_LIMITS.maxCells)
		return undefined;
	const justify = last(declarations, 'justify-content') ?? '';
	const alignItems = last(declarations, 'align-items') ?? '';
	let gap = 0;
	for (const [name, value] of declarations)
		if (name === 'gap' || name === 'column-gap') {
			const tokens = cssTokens(value);
			const points = cssLength(name === 'gap' ? (tokens[1] ?? tokens[0]) : tokens[0], text.size);
			if (points !== undefined) gap = Math.min(Math.max(points, 0), 200);
		}
	const cells: EmailTableCell[] = [];
	/** The empty cells between items: the gap, and the room `justify-content` spreads. */
	const spacers: EmailTableCell[] = [];
	const spacer = (): EmailTableCell => {
		const cell: EmailTableCell = { blocks: [], colSpan: 1, style: {}, valign: 'top' };
		if (gap > 0) cell.style.width = { pt: gap };
		spacers.push(cell);
		return cell;
	};
	let grows = false;
	const spread = /^space-(between|around|evenly)$/.test(justify);
	const add = (cell: EmailTableCell) => {
		if (cells.length && (gap > 0 || spread)) cells.push(spacer());
		cells.push(cell);
	};
	let loose: HtmlNode[] = [];
	const addLoose = () => {
		if (loose.some((part) => typeof part !== 'string' || part.trim()))
			add({ blocks: blocksOf(loose, text, context), colSpan: 1, style: {}, valign: 'top' });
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
			if (
				cells.length >= EMAIL_TABLE_LIMITS.maxColumns - 1 ||
				context.cells >= EMAIL_TABLE_LIMITS.maxCells
			) {
				// Past the bounds, the rest joins the last item.
				cells.at(-1)?.blocks.push(...blocksOf([child], text, context));
				continue;
			}
			context.cells++;
			const item = flexItem(own, styled.text.size);
			if (item.grow > 0) grows = true;
			const self = last(own, 'align-self');
			const valign = VALIGN[self && self !== 'auto' ? self : alignItems] ?? 'top';
			if (child.name === 'img' || child.name === 'table') {
				add({ blocks: blocksOf([child], text, context), colSpan: 1, style: {}, valign });
				continue;
			}
			const childText = { ...styled.text };
			if (child.name === 'a' && child.attrs.get('href')) childText.href = child.attrs.get('href')!;
			const style = boxStyle(styled.box, childText) ?? {};
			const width = styled.box.width ?? item.basis;
			add({
				blocks: blocksOf(child.children, childText, context),
				colSpan: 1,
				style: {
					...(style.background && { background: style.background }),
					...(style.backgroundImage && { backgroundImage: style.backgroundImage }),
					...(style.borders && { borders: style.borders }),
					...(style.padding && { padding: style.padding }),
					...(width && { width }),
				},
				valign,
				...(styled.box.height && { height: styled.box.height }),
				...(item.grow > 0 && { grow: Math.min(item.grow, 1000) }),
			});
		}
		addLoose();
	} finally {
		context.tables--;
	}
	if (spread && !grows && cells.length) {
		// The free room goes between the items (and around them), not into them.
		for (const cell of spacers) cell.grow = 2;
		if (justify !== 'space-between') {
			const edge = justify === 'space-around' ? 1 : 2;
			const first = spacer();
			const end = spacer();
			first.grow = end.grow = edge;
			delete first.style.width;
			delete end.style.width;
			cells.unshift(first);
			cells.push(end);
		}
	}
	const rtl = text.direction === 'rtl';
	const fill = grows || spread || justify === 'stretch';
	const align = /^(center)$/.test(justify)
		? 'center'
		: /^(flex-end|end)$/.test(justify)
			? rtl
				? 'left'
				: 'right'
			: justify === 'right' || (rtl && justify !== 'left')
				? 'right'
				: undefined;
	const row: EmailBlock = {
		kind: 'table',
		rows: [{ cells }],
		style: { ...(fill && { width: { percent: 100 } }), ...(align && { align }) },
		cellSpacing: 0,
		collapse: false,
		...(rtl && { rtl: true }),
	};
	const outer = boxStyle(box, text);
	if (!outer) return { ...row, ...spacing(box) };
	return { kind: 'box', blocks: [row], style: outer, ...spacing(box) };
}
