import { twipsToPixels, type SignedTwips } from '../index';
import type { TableFloatingPosition } from '../table-model';
import { sameTextFrame } from './same-text-frame';
import type { LayoutTable, LayoutTableFloating, LayoutTableRow, LayoutTextFrame } from './input';

/**
 * A floating table's frame for layout. Measured in Word 16 (floating-table fixtures): `text` is the
 * text column horizontally and, vertically, the top of the paragraph that follows the table; an
 * absent `w:vertAnchor` measures from the top margin, and an absent `w:horzAnchor` from the column
 * (the same as the margin for a single-column page). `tblpXSpec`/`tblpYSpec` win over the offsets;
 * `inline` keeps the table at its place in the flow. Before mode 15 the table stands out of any of
 * these places by what lies outside its text (`outerCellMarginsPx`).
 */
export function floatingFrame(
	position: TableFloatingPosition,
	outerCellMarginsPx?: LayoutTableFloating['outerCellMarginsPx'],
): LayoutTableFloating {
	const px = (twips: SignedTwips | undefined) => (twips === undefined ? 0 : twipsToPixels(twips));
	const relativeFromH =
		position.horizontalAnchor === 'page' || position.horizontalAnchor === 'margin'
			? position.horizontalAnchor
			: 'column';
	const relativeFromV =
		position.verticalAnchor === 'page'
			? 'page'
			: position.verticalAnchor === 'text' || position.yAlign === 'inline'
				? 'paragraph'
				: 'margin';
	const alignV = position.yAlign === 'inline' ? undefined : position.yAlign;
	return {
		...(position.allowOverlap !== undefined ? { allowOverlap: position.allowOverlap } : {}),
		relativeFromH,
		...(position.xAlign ? { alignH: position.xAlign } : {}),
		offsetXPx: px(position.xTwips),
		...(outerCellMarginsPx ? { outerCellMarginsPx } : {}),
		relativeFromV,
		...(alignV ? { alignV } : {}),
		offsetYPx: position.yAlign === 'inline' ? 0 : px(position.yTwips),
		distance: {
			topPx: px(position.topFromTextTwips),
			rightPx: px(position.rightFromTextTwips),
			bottomPx: px(position.bottomFromTextTwips),
			leftPx: px(position.leftFromTextTwips),
		},
	};
}

function sharedRowFrame(row: LayoutTableRow): LayoutTextFrame | undefined {
	const cell = row.cells[0];
	const first = cell?.blocks?.[0] ?? cell?.paragraphs[0];
	const frame = first?.kind === 'paragraph' ? first.textFrame : undefined;
	if (
		!frame ||
		frame.wrap !== 'around' ||
		frame.relativeFromV !== 'paragraph' ||
		frame.alignV ||
		frame.offsetYPx < 0
	)
		return undefined;
	return row.cells.every((part) =>
		(part.blocks ?? part.paragraphs).every(
			(block) => block.kind === 'paragraph' && sameTextFrame(frame, block.textFrame),
		),
	)
		? frame
		: undefined;
}

export function hasFramedTableRows(table: LayoutTable): boolean {
	return !table.floating && table.rows.some(sharedRowFrame);
}

/** Contiguous rows whose paragraphs share a frame form a floating table with the source grid. */
export function paragraphFramedTableGroups(table: LayoutTable): LayoutTable[] | undefined {
	if (table.floating) return undefined;
	const frames = table.rows.map(sharedRowFrame);
	if (!frames.some(Boolean)) return undefined;

	const { autofit: _autofit, ...resolved } = table;
	const groups: LayoutTable[] = [];
	let endOfMerge = 0;
	let previous: LayoutTextFrame | undefined;
	for (const [index, row] of table.rows.entries()) {
		const frame = frames[index];
		if (index === 0 || (frame !== previous && !sameTextFrame(frame, previous))) {
			if (index < endOfMerge) return undefined;
			const rightPadding = row.cells.at(-1)?.padding?.right ?? 0;
			groups.push({
				...resolved,
				rows: [],
				...(frame && {
					floating: {
						allowOverlap: false,
						relativeFromH: frame.relativeFromH,
						...(frame.alignH && { alignH: frame.alignH }),
						offsetXPx: frame.offsetXPx + (table.indentPx ?? 0),
						paragraphFrameIndentPx: frame.alignH ? 0 : (table.indentPx ?? 0),
						...(frame.relativeFromH === 'page' &&
							!frame.alignH &&
							frame.offsetXPx === 0 && { autoParagraphFrameX: true as const }),
						relativeFromV: frame.relativeFromV,
						offsetYPx: frame.offsetYPx,
						distance: {
							topPx: frame.vSpacePx,
							// The wrapped text can use the framed row's trailing cell margin.
							rightPx: frame.hSpacePx - rightPadding + (frame.hSpacePx === 0 ? 1.5 : 1),
							bottomPx: frame.vSpacePx,
							leftPx: frame.hSpacePx,
						},
					},
				}),
			});
			previous = frame;
		}
		const clearFrame = (paragraph: import('./input').LayoutParagraph) => {
			const { textFrame: _frame, ...content } = paragraph;
			return content;
		};
		groups.at(-1)!.rows.push(
			frame
				? {
						...row,
						cells: row.cells.map((cell) => ({
							...cell,
							paragraphs: cell.paragraphs.map(clearFrame),
							...(cell.blocks
								? {
										blocks: cell.blocks.map((block) =>
											block.kind === 'paragraph' ? clearFrame(block) : block,
										),
									}
								: {}),
						})),
					}
				: row,
		);
		endOfMerge = Math.max(endOfMerge, ...row.cells.map((cell) => index + (cell.rowSpan ?? 1)));
	}
	return groups;
}
