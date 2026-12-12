import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import {
	createDocument,
	eighthPoints,
	loadDocx,
	twips,
	type DocumentModel,
	type Paragraph,
	type Table,
	type TableBorderSide,
} from '../index';
import { createFakeMeasurer, layoutDocumentModel } from './index';

const measurer = createFakeMeasurer();
const paragraph = (id: string, text: string): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [{ text }],
	spacingBeforeTwips: twips(0),
	spacingAfterTwips: twips(0),
});

it('ignores a page break within a table cell, keeping an ordinary line break (#640)', () => {
	const model = (withPageBreak: boolean): DocumentModel => ({
		...createDocument(),
		blocks: [
			{
				type: 'table',
				id: 'table',
				rows: [
					[
						{
							paragraphs: [
								{
									...paragraph('a', ''),
									runs: [
										{ text: 'Before' },
										...(withPageBreak ? [{ text: '', break: 'page' as const }] : []),
										{ text: ' after' },
										{ text: '\n' },
										{ text: 'Second line' },
									],
								},
							],
						},
					],
				],
			},
			paragraph('after', 'After the table'),
		],
	});
	const layout = (pageBreak: boolean) => layoutDocumentModel(model(pageBreak), measurer);
	const control = layout(false);
	const result = layout(true);
	const table = result.pages[0]?.columns[0]?.blocks[0];
	if (table?.kind !== 'table') throw new Error('Expected a table');
	const lines = table.rows[0]?.cells[0]?.[0]?.lines;
	expect(lines?.map((line) => line.fragments.map((fragment) => fragment.text).join(''))).toEqual([
		'Before after',
		'Second line',
	]);
	expect(result.pages[0]?.columns[0]?.blocks.at(-1)?.yPx).toBe(
		control.pages[0]?.columns[0]?.blocks.at(-1)?.yPx,
	);
	expect(result.pages).toHaveLength(1);
});

it.each([
	{ unbordered: 0, style: 'single', size: 8, color: '000000', rowBorderPt: 1 },
	{ unbordered: 2, style: 'single', size: 8, color: 'FF0000', rowBorderPt: 1 },
	{ unbordered: 2, style: 'single', size: 16, color: '000000', rowBorderPt: 2 },
	// A double rule takes its nominal 3 x sz / 8 pt in the rows, not its 0.12 pt-floored bands (2228).
	{ unbordered: 2, style: 'double', size: 8, color: '000000', rowBorderPt: 3 },
] as const)(
	'reserves $rowBorderPt pt for $style borders with unbordered column $unbordered (#644)',
	({ unbordered, style, size, color, rowBorderPt }) => {
		const edge: TableBorderSide = { style: 'single', sizeEighthPoints: eighthPoints(8) };
		const wide: TableBorderSide = { style, sizeEighthPoints: eighthPoints(size), color };
		const table: Table = {
			type: 'table',
			id: 'table',
			grid: [twips(2000), twips(2000), twips(2000)],
			layout: 'fixed',
			rowProperties: Array.from({ length: 4 }, () => ({ heightTwips: twips(1000) })),
			rows: Array.from({ length: 4 }, (_, row) =>
				Array.from({ length: 3 }, (_, col) => {
					const horizontal = col === 1 ? wide : edge;
					return {
						paragraphs: [paragraph(`cell-${row}-${col}`, 'Text')],
						...(col !== unbordered && {
							borders: {
								...(row === 0 ? { top: horizontal } : {}),
								bottom: horizontal,
								left: edge,
								right: edge,
							},
						}),
					};
				}),
			),
		};
		const result = layoutDocumentModel(
			{ ...createDocument(), blocks: [table, paragraph('after', 'After')] },
			measurer,
		);
		const first = result.pages[0]?.columns[0]?.blocks[0];
		if (first?.kind !== 'table') throw new Error('Expected a table');
		expect(first.rows).toHaveLength(4);
		first.rows.forEach((row, index) => {
			expect(row.yPx * 0.75).toBeCloseTo(index * (50 + rowBorderPt), 5);
			const cellStarts = row.cells.map((cell) => cell[0]?.yPx);
			expect(new Set(cellStarts).size).toBe(1);
		});
		expect(first.heightPx * 0.75).toBeCloseTo(200 + 5 * rowBorderPt, 5);
	},
);

it.each([
	['box-hanging-indent.docx', 1],
	['box-left-indent.docx', 3],
])('aligns border boxes with matching hanging edges in %s (#652)', async (name, groups) => {
	const bytes = await readFile(new URL(`./fixtures/word-layout-reports/${name}`, import.meta.url));
	const { model } = await loadDocx(bytes);
	const result = layoutDocumentModel(model, measurer);
	const boxes =
		result.pages[0]?.columns[0]?.blocks.filter((block) => block.kind === 'paragraph') ?? [];
	const bordered = boxes.filter((box) => box.frame?.borders);
	expect(bordered).toHaveLength(5);
	expect(bordered.filter((box) => box.frame?.borders?.top)).toHaveLength(groups);
	expect(bordered.filter((box) => box.frame?.borders?.bottom)).toHaveLength(groups);
	if (groups === 1) expect(new Set(bordered.map((box) => box.frame?.leftPx))).toHaveLength(1);
});

it('extends just the bordered paragraph frames beyond both text indents (#641)', () => {
	const line: TableBorderSide = {
		style: 'single',
		sizeEighthPoints: eighthPoints(4),
		spacePoints: 1,
	};
	const result = layoutDocumentModel(
		{
			...createDocument(),
			blocks: [
				{
					...paragraph('border', 'Border'),
					indentLeftTwips: twips(851),
					borders: { bottom: line },
				},
				{ ...paragraph('control', 'Control'), indentLeftTwips: twips(851) },
			],
		},
		measurer,
	);
	const column = result.pages[0]?.columns[0];
	const bordered = column?.blocks[0];
	if (bordered?.kind !== 'paragraph') throw new Error('Expected a paragraph');
	const frame = bordered.frame!;
	expect(frame.leftPx * 0.75).toBeCloseTo(851 / 20 - 1.4, 1);
	expect((frame.leftPx + frame.widthPx - column!.widthPx) * 0.75).toBeCloseTo(1.4, 1);
});
