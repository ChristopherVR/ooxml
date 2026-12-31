/**
 * Native tables for outline slides: a strong heading row and hairlines between the others.
 *
 * The look is written on the cells, in theme colours, over PowerPoint's plain built-in style.
 * PowerPoint 16 reads a table style of the deck's own but draws such a table as a bare grid.
 *
 * @module outline/table
 */
import type { SlideBuilder } from '../builders/sdk/SlideBuilder';
import type { TableCellBorderInput } from '../builders/sdk/types';
import type { TablePptxElement } from '../types';
import type { PptxThemeColorRef } from '../types/color-ref';
import { designColor } from './chart';
import { ink } from './deck-decor';
import type { DeckDesign, Frame } from './deck-design-types';
import { AFTER_NUMBERS, startsAfterNumbers, type TableLayout } from './table-layout';

/** PowerPoint's "No Style, No Grid". */
const PLAIN_STYLE = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}';

/** Fill and text of the heading row. No fill leaves a heavy line under it. */
export function tableHeading(design: DeckDesign): {
	fill?: PptxThemeColorRef;
	text: PptxThemeColorRef;
} {
	if (design.panel === 'rule') return { text: ink('tx1') };
	return design.dark
		? { fill: ink('bg2'), text: ink('tx1') }
		: { fill: ink('tx2'), text: ink('bg1') };
}

export function addTable(
	builder: SlideBuilder,
	table: TableLayout,
	design: DeckDesign,
	frame: Frame,
	title: string,
): void {
	const { rows, size, columnWidths, rowHeights, numeric } = table;
	const paint = (ref: PptxThemeColorRef) => ({
		color: designColor(design, ref),
		themeColorRef: ref,
	});
	const line = (width: number, ref: PptxThemeColorRef): TableCellBorderInput => ({
		width,
		...paint(ref),
	});
	const heading = tableHeading(design);
	const strong = line(2, ink('accent1'));
	const hairline = line(1, design.rule);
	builder.addTable(
		{
			firstRow: true,
			style: PLAIN_STYLE,
			columnWidths,
			rows: rows.map((cells, r) => ({
				height: rowHeights[r]!,
				cells: cells.map((text, c) => ({
					text,
					style: {
						fontSize: size,
						verticalAlignment: 'middle' as const,
						...paint(r ? ink('tx1') : heading.text),
						...(!r && { bold: true }),
						...(numeric[c] && { alignment: 'right' as const }),
					},
					...(!r && heading.fill && { fill: { type: 'solid' as const, ...paint(heading.fill) } }),
					// Neighbours share an edge, so both say the same.
					borders: {
						bottom: r ? hairline : strong,
						...(r && { top: r === 1 ? strong : hairline }),
					},
				})),
			})),
		},
		{ ...frame, height: rowHeights.reduce((sum, height) => sum + height, 0) },
	);
	const element = builder.build().elements.at(-1) as TablePptxElement;
	for (const row of element.tableData?.rows ?? [])
		for (const [c, cell] of row.cells.entries())
			if (startsAfterNumbers(numeric, c)) cell.style = { ...cell.style, marginLeft: AFTER_NUMBERS };
	element.altText = `Table: ${title}. ${rows.length - 1} rows with ${rows[0]!.join(', ')}.`;
	element.placeholderXml = { '@_idx': '1' };
}
