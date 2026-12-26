import { expect, it } from 'vitest';
import {
	createDocument,
	eighthPoints,
	twips,
	type Table,
	type TableBorderSide,
	type TableCell,
} from './index';
import { adaptDocumentModel, type LayoutTable } from './layout';
import { tableCellViews } from './ui/table-cell-views';

// Measured in the PDF Word 16.0.20625 exports: the first and last cell of every row have the
// table's outer borders, also where the row leaves out columns at its start or end.
const side = (color: string): TableBorderSide => ({
	style: 'single',
	sizeEighthPoints: eighthPoints(12),
	color,
});
const column = twips(1500);
const outer = side('#FF0000');
const inner = side('#0000FF');
const row = (...texts: string[]): TableCell[] =>
	texts.map((text) => ({ paragraphs: [{ type: 'paragraph', id: text, runs: [{ text }] }] }));
const table: Table = {
	type: 'table',
	id: 't',
	grid: [column, column, column],
	layout: 'fixed',
	borders: { top: outer, right: outer, bottom: outer, left: outer, insideH: inner, insideV: inner },
	rows: [row('a', 'b', 'c'), row('d', 'e'), row('f', 'g')],
	rowProperties: [
		{},
		{ gridAfter: 1, widthAfterTwips: column },
		{ gridBefore: 1, widthBeforeTwips: column },
	],
};
const expected = [
	[
		['#FF0000', '#0000FF'],
		['#0000FF', '#0000FF'],
		['#0000FF', '#FF0000'],
	],
	[
		['#FF0000', '#0000FF'],
		['#0000FF', '#FF0000'],
	],
	[
		['#FF0000', '#0000FF'],
		['#0000FF', '#FF0000'],
	],
];

it('gives the ends of a row the outer borders in the editing view', () => {
	const sides = tableCellViews(table).map((views) =>
		views.map(({ attrs }) => {
			const borders = JSON.parse(String(attrs.borders));
			return [borders.left.color, borders.right.color];
		}),
	);
	expect(sides).toEqual(expected);
});

it('gives the ends of a row the outer borders in Print Layout', () => {
	const model = { ...createDocument(), blocks: [table] };
	const laidOut = adaptDocumentModel(model).sections[0]!.blocks[0] as LayoutTable;
	const sides = laidOut.rows.map(({ cells }) =>
		cells.map(({ borders }) => [borders?.left?.color, borders?.right?.color]),
	);
	expect(sides).toEqual(expected);
});
