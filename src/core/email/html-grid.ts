// A grid container of a mail body (`display: grid`): its items as the cells of a table whose
// layout, once it knows the width, sets them in rows and columns (`layout-grid`). A grid of one
// column is a stack of blocks, which breaks over pages like any other text.

import { computeStyle, type BoxState, type TextState } from './computed-style';
import {
	AUTO_TRACK,
	fixedGridWidth,
	gridArea,
	gridAreas,
	gridLines,
	gridTracks,
	MAX_GRID_COLUMNS,
	MAX_GRID_ROWS,
	type EmailGrid,
	type EmailGridAreas,
	type EmailGridLines,
	type EmailGridPlace,
} from './css-grid';
import { cssTokens } from './css-values';
import { itemBlocks } from './grid-place';
import type { EmailBlock, EmailTableCell } from './html-blocks';
import { gaps, last, VALIGN } from './html-flex';
import { blocksOf } from './html-flow';
import { boxStyle, spacing, type FlowContext } from './html-flow-style';
import { elementDeclarations, type Declarations } from './html-style';
import { EMAIL_TABLE_LIMITS } from './html-table';
import type { HtmlElement, HtmlNode } from './html-tree';

/** Items set in rows and columns; the rest of a longer grid follows as blocks. */
export const MAX_GRID_ITEMS = 5000;

/** Elements whose own markers, headings or layout the block flow reads from the element itself. */
const WHOLE = /^(?:img|svg|table|[uo]l|li|dl|hr|blockquote|pre|h[1-6])$/;

/** What the declarations of a container say of its tracks, in cascade order. */
function readGrid(declarations: Declarations, text: TextState) {
	const { gap, rowGap } = gaps(declarations, text.size);
	const none = { tracks: [] };
	const grid: EmailGrid = {
		columns: none,
		rows: none,
		autoColumns: [],
		autoRows: [],
		columnGap: gap,
		rowGap,
	};
	let areas: EmailGridAreas | undefined;
	const columns = (value: string) => gridTracks(value, text.size, MAX_GRID_COLUMNS);
	const rows = (value: string) => gridTracks(value, text.size, MAX_GRID_ROWS);
	for (const [name, value] of declarations)
		if (name === 'grid-template-columns') grid.columns = columns(value) ?? grid.columns;
		else if (name === 'grid-template-rows') grid.rows = rows(value) ?? grid.rows;
		else if (name === 'grid-template-areas') areas = gridAreas(value);
		else if (name === 'grid-auto-columns') grid.autoColumns = columns(value)?.tracks ?? [];
		else if (name === 'grid-auto-rows') grid.autoRows = rows(value)?.tracks ?? [];
		else if (name === 'grid-auto-flow') grid.down = /\bcolumn\b/i.test(value);
		else if (name === 'grid' || name === 'grid-template') {
			const [above = '', beside = 'none'] = value.slice(0, 4096).split('/', 2);
			areas = gridAreas(above);
			const flow = /^\s*auto-flow(?:\s+dense)?\b/i;
			grid.down = flow.test(beside);
			const sizes = (list: string) => list.replace(/"[^"]*"|'[^']*'/g, ' ').replace(flow, ' ');
			const own = { rows: rows(sizes(above)) ?? none, columns: columns(sizes(beside)) ?? none };
			grid.autoRows = flow.test(above) ? own.rows.tracks : [];
			grid.autoColumns = grid.down ? own.columns.tracks : [];
			grid.rows = flow.test(above) ? none : own.rows;
			grid.columns = grid.down ? none : own.columns;
		}
	const justify =
		last(declarations, 'justify-content') ??
		cssTokens(last(declarations, 'place-content') ?? '').at(-1) ??
		'';
	const where = /^(?:space-)?(center|end|right|start|left|between|around|evenly)$/.exec(
		justify.replace('flex-', ''),
	)?.[1];
	if (where === 'left') grid.justify = 'start';
	else if (where === 'right') grid.justify = 'end';
	else if (where) grid.justify = where as NonNullable<EmailGrid['justify']>;
	return { grid, areas };
}

/** Where an item asks to go, or `undefined` for the next free place. */
function placeOf(
	declarations: Declarations,
	areas: EmailGridAreas | undefined,
): EmailGridPlace | undefined {
	let place: EmailGridPlace = { row: {}, column: {} };
	const side = (lines: EmailGridLines, edge: string, value: string): EmailGridLines => {
		const { start, end, ...span } = lines;
		if (edge === 'start')
			return { ...span, ...(end !== undefined && { end }), ...gridLines(value) };
		return { ...span, ...(start !== undefined && { start }), ...gridLines(`/${value}`) };
	};
	for (const [name, value] of declarations) {
		const line = /^grid-(row|column)(?:-(start|end))?$/.exec(name);
		if (name === 'grid-area') place = gridArea(value, areas);
		else if (line) {
			const axis = line[1] as 'row' | 'column';
			const lines = line[2] ? side(place[axis], line[2], value) : gridLines(value);
			place = { ...place, [axis]: lines };
		}
	}
	return Object.keys(place.row).length || Object.keys(place.column).length ? place : undefined;
}

/** The last row line or span `place` names: rows it can make the layout go through. */
const reach = ({ row: { start = 0, end = 0, span = 0 } }: EmailGridPlace) =>
	Math.max(Math.abs(start), Math.abs(end)) + span;

/** The block of a grid container, or `undefined` to flow it as blocks past the bounds. */
export function gridBlock(
	node: HtmlElement,
	text: TextState,
	container: BoxState,
	context: FlowContext,
): EmailBlock | undefined {
	if (
		context.tables >= EMAIL_TABLE_LIMITS.maxDepth ||
		context.cells >= EMAIL_TABLE_LIMITS.maxCells
	) {
		context.simplified.add('Grids nested too deep are printed as one block under another.');
		return undefined;
	}
	const declarations = elementDeclarations(node, context.sheet);
	const { grid, areas } = readGrid(declarations, text);
	if (container.display === 'inline-grid') grid.shrink = true;
	const { tracks, repeat } = grid.columns;
	if (areas && !repeat && tracks.length < areas.columns) {
		// The areas name columns that the track list leaves out.
		const auto = grid.autoColumns.length ? grid.autoColumns : [AUTO_TRACK];
		const more = Array.from(
			{ length: areas.columns - tracks.length },
			(_, index) => auto[index % auto.length]!,
		);
		grid.columns = { tracks: [...tracks, ...more] };
	}
	const placeItems = cssTokens(last(declarations, 'place-items') ?? '');
	const align = last(declarations, 'align-items') ?? placeItems[0] ?? '';
	const justify = last(declarations, 'justify-items') ?? placeItems.at(-1) ?? '';
	context.cells += grid.rows.tracks.length;
	const cells: EmailTableCell[] = [];
	let loose: HtmlNode[] = [];
	const addLoose = () => {
		// Line breaks are part of the text around them, and nothing without any.
		if (loose.some((part) => typeof part === 'string' && part.trim()))
			cells.push({
				blocks: blocksOf(loose, text, context),
				colSpan: 1,
				style: {},
				valign: VALIGN[align] ?? 'top',
			});
		loose = [];
	};
	let rest: EmailBlock[] = [];
	context.tables++;
	try {
		for (const [index, child] of node.children.entries()) {
			if (typeof child === 'string' || child.name === 'br') {
				loose.push(child);
				continue;
			}
			addLoose();
			if (cells.length >= MAX_GRID_ITEMS || context.cells >= EMAIL_TABLE_LIMITS.maxCells) {
				rest = blocksOf(node.children.slice(index), text, context);
				break;
			}
			const own = elementDeclarations(child, context.sheet);
			const styled = computeStyle(own, text);
			if (styled.box.hidden) continue;
			context.cells++;
			const place = placeOf(own, areas);
			if (place) context.cells += reach(place);
			const placeSelf = cssTokens(last(own, 'place-self') ?? '');
			const pick = (self: string | undefined, all: string) =>
				self && self !== 'auto' ? self : all;
			const cell = itemCell(child, styled, text, context, {
				align: pick(last(own, 'align-self') ?? placeSelf[0], align),
				justify: pick(last(own, 'justify-self') ?? placeSelf.at(-1), justify),
			});
			if (place) cell.place = place;
			cells.push(cell);
		}
		addLoose();
	} finally {
		context.tables--;
	}
	const blocks = [
		...(isStack(grid, cells) ? stack(cells, grid) : [gridRow(cells, grid, text)]),
		...rest,
	];
	return { kind: 'box', blocks, style: boxStyle(container, text) ?? {}, ...spacing(container) };
}

/** One item: its decoration is the cell's, which fills its area, unless it is a box inside it. */
function itemCell(
	node: HtmlElement,
	{ text: own, box }: { text: TextState; box: BoxState },
	parent: TextState,
	context: FlowContext,
	{ align, justify }: { align: string; justify: string },
): EmailTableCell {
	const cell: EmailTableCell = {
		blocks: [],
		colSpan: 1,
		style: {},
		valign: VALIGN[align] ?? 'top',
	};
	if (WHOLE.test(node.name) || /flex|grid|table/.test(box.display ?? '')) {
		cell.blocks = blocksOf([node], parent, context);
		return cell;
	}
	const href = node.name === 'a' && node.attrs.get('href');
	const text = href ? { ...own, href } : own;
	const blocks = blocksOf(node.children, text, context);
	const style = boxStyle(box, text) ?? {};
	const margins = spacing(box);
	const { width, maxWidth, marginLeft, marginRight } = style;
	if (width || maxWidth || marginLeft || marginRight || Object.keys(margins).length) {
		if ((width || maxWidth) && !box.margin.includes('auto')) {
			if (justify === 'center') style.align = 'center';
			else if (/^(?:flex-)?end$|^right$/.test(justify)) style.align = 'right';
		}
		cell.blocks = [{ kind: 'box', blocks, style, ...margins }];
		return cell;
	}
	const { height, align: _align, ...decoration } = style;
	return { ...cell, blocks, style: decoration, ...(height && { height }) };
}

/** Whether the items can only go one under another, each as wide as the grid. */
function isStack({ columns, down, shrink, justify }: EmailGrid, cells: readonly EmailTableCell[]) {
	const only = columns.tracks[0]?.max ?? 'auto';
	return (
		!down &&
		!shrink &&
		!columns.repeat &&
		columns.tracks.length < 2 &&
		(typeof only === 'object' ? 'fr' in only : only === 'auto' && !justify) &&
		!cells.some((cell) => cell.place)
	);
}

/** The items one under another with the row gap between them. */
const stack = (cells: readonly EmailTableCell[], { rowGap }: EmailGrid): EmailBlock[] =>
	cells.flatMap((cell, index) => [
		...(index && rowGap ? [{ kind: 'box' as const, blocks: [], style: { height: rowGap } }] : []),
		...itemBlocks(cell),
	]);

const gridRow = (cells: EmailTableCell[], grid: EmailGrid, text: TextState): EmailBlock => ({
	kind: 'table',
	rows: [{ cells }],
	style: {},
	cellSpacing: 0,
	collapse: false,
	...(text.direction === 'rtl' && { rtl: true }),
	grid: { ...grid, fixed: fixedGridWidth(grid) },
});
