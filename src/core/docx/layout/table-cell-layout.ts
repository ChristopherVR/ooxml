import { reservedBorderPx } from './border-reserve';
import { nestedFragmentEdges } from './nested-fragment-edges';
import { nestedFrameProfile } from './nested-frame-profile';
import { cellVerticalOffset } from './result';
import type { LayoutBlock, LayoutParagraph, LayoutTable, LayoutTableCell } from './input';
import {
	nestedFloatExclusion,
	nestedFloatPlacement,
	type NestedFloatPlacement,
} from './nested-float-table';
import type { Exclusion } from './wrap';
import type { LayoutParagraphBox, LayoutTableBox } from './result';
import type { TextMeasurer } from './measure';
import { layoutRow, stackParagraphs } from './table-layout';
import { TableFragmentBorders } from './table-border-layout';
import { settleSpacedRows } from './spaced-row-fragments';
import { layoutSpacedRow, spacedLineInsets } from './table-cell-spacing';
import { resolveTableAutofit } from './table-autofit';
import type { CellSides } from './cell-floats';
import { nestedTurnedCells, type RotatedTableCell } from './rotated-table-cell-layout';
import type { TokenPosition } from './text-breaks';
import { wordPdfBorderPx } from '../pdf-export/pdf-units';
/** All nested source paragraphs, in OOXML story order. */
export function cellParagraphs(cell: LayoutTableCell): LayoutParagraph[] {
	const walk = (blocks: LayoutBlock[]): LayoutParagraph[] =>
		blocks.flatMap((block) =>
			block.kind === 'paragraph'
				? [block]
				: block.rows.flatMap((row) => row.cells.flatMap(cellParagraphs)),
		);
	return cell.blocks ? walk(cell.blocks) : cell.paragraphs;
}
/** Project read-only nested cell stories using the same paragraph and row layout as body tables. */
export function stackCellBlocks(
	cell: LayoutTableCell,
	width: number,
	measurer: TextMeasurer,
	note: (message: string) => void,
	top: number,
	starts?: ReadonlyMap<string, TokenPosition>,
	physicalFragments = false,
	sides?: CellSides,
): { heightPx: number; boxes: LayoutParagraphBox[]; tables?: LayoutTableBox[] } {
	if (!cell.blocks)
		return stackParagraphs(
			starts ? cell.paragraphs.filter((p) => starts.has(p.id)) : cell.paragraphs,
			width,
			measurer,
			note,
			top,
			starts,
			sides,
			Boolean(cell.addParagraphSpacing),
		);
	const blocks = cell.blocks;
	const taken: Exclusion[] = [];
	let floatBottom = 0;
	let y = top;
	const boxes: LayoutParagraphBox[] = [];
	const tables: LayoutTableBox[] = [];
	let pendingParagraphs: LayoutParagraph[] = [];
	const flushParagraphs = () => {
		if (!pendingParagraphs.length) return;
		const result = stackParagraphs(
			pendingParagraphs,
			width,
			measurer,
			note,
			y,
			starts,
			sides,
			Boolean(cell.addParagraphSpacing),
			taken,
		);
		boxes.push(...result.boxes);
		y = result.heightPx;
		pendingParagraphs = [];
	};
	/** Lays a nested table's rows out as one frame whose top is `frameTop` in the cell. */
	const layOutFrame = (
		block: Extract<LayoutBlock, { kind: 'table' }>,
		x: number,
		frameTop: number,
	): LayoutTableBox => {
		const edges = physicalFragments ? nestedFragmentEdges(block) : undefined;
		const tableWidth = block.widthPx ?? width;
		const profile = nestedFrameProfile(block, tableWidth);
		const reserveBorders = profile !== undefined;
		const paintedWidth = tableWidth + (profile ? (profile.leftPx + profile.rightPx) / 2 : 0);
		let rowTop = frameTop;
		// Rows with cell spacing share the table's borders, which each is laid out with.
		const shared = new TableFragmentBorders();
		const turned = new Map<number, ReadonlyMap<number, RotatedTableCell>>();
		const frame: LayoutTableBox = {
			kind: 'table',
			blockId: block.id,
			xPx: x,
			widthPx: paintedWidth,
			yPx: frameTop,
			heightPx: 0,
			rows: [],
			...(block.mirrored && { mirrored: true as const }),
			...(edges ? { fragmentEdges: edges } : {}),
		};
		for (const row of block.rows) {
			if (
				starts &&
				!row.cells.some((nested) => cellParagraphs(nested).some((p) => starts.has(p.id)))
			)
				continue;
			const visibleRow =
				edges && starts && !frame.rows.length
					? {
							...row,
							cells: row.cells.map((cell, index) => ({
								...cell,
								borders: { ...cell.borders, top: edges.top[index]! },
							})),
						}
					: row;
			const spacing = visibleRow.cellSpacing;
			const layout = spacing
				? layoutSpacedRow(
						{ ...visibleRow, cellSpacing: spacing },
						tableWidth,
						measurer,
						note,
						undefined,
						starts,
						undefined,
						sides?.drawingSizePage,
					)
				: layoutRow(
						visibleRow,
						tableWidth,
						measurer,
						note,
						undefined,
						starts,
						reserveBorders,
						profile?.leftPx,
						undefined,
						sides?.drawingSizePage,
					);
			rowTop += shared.remove(frame.rows.at(-1));
			const lineInsets = layout.spacing && spacedLineInsets(layout.spacing);
			if (layout.rotatedCells) turned.set(frame.rows.length, layout.rotatedCells);
			frame.rows.push({
				yPx: rowTop - frameTop,
				heightPx: layout.heightPx,
				repeated: false,
				cells: layout.cells,
				geometry: layout.geometry,
				...(layout.cellTables ? { cellTables: layout.cellTables } : {}),
				...(layout.spacing ? { spacing: layout.spacing } : {}),
			});
			layout.cells.forEach((paragraphs, index) => {
				const geometry = layout.geometry[index]!;
				for (const paragraph of paragraphs)
					boxes.push({
						...paragraph,
						yPx: rowTop + paragraph.yPx + cellVerticalOffset(geometry, layout.heightPx),
						xPx: x + geometry.xPx + geometry.paddingLeftPx + (paragraph.xPx ?? 0),
						widthPx:
							paragraph.widthPx ??
							Math.max(1, geometry.widthPx - geometry.paddingLeftPx - geometry.paddingRightPx),
						nested: true,
						...(edges ? { tableFragmentBottomPx: reservedBorderPx(edges.bottom[index]) } : {}),
						tableFrameInsets: {
							top:
								(paragraph.tableFrameInsets?.top ?? 0) +
								(lineInsets?.top ?? reservedBorderPx(geometry.borders?.top)),
							bottom:
								(paragraph.tableFrameInsets?.bottom ?? 0) +
								(lineInsets?.bottom ??
									(reserveBorders ? reservedBorderPx(geometry.borders?.bottom) : 0)),
						},
					});
			});
			rowTop += layout.heightPx;
			shared.record(layout.spacing && layout.borderBottomPx);
		}
		rowTop += shared.restore(frame.rows.at(-1));
		if (block.cellSpacing) settleSpacedRows(frame.rows);
		if (turned.size)
			boxes.push(...nestedTurnedCells(frame.rows, turned, x, frameTop, measurer, note, starts));
		const bottomBorder = profile?.bottomPx ?? 0;
		if (frame.rows.length) {
			frame.rows.at(-1)!.heightPx += bottomBorder;
			rowTop += bottomBorder;
			frame.heightPx = rowTop - frameTop;
			tables.push(frame);
		}
		return frame;
	};
	// Floating tables the cell's text runs beside: those placed from the cell top come first, so
	// the text before them in the story runs beside them too.
	const beside = new Map<number, NestedFloatPlacement>();
	if (!starts)
		blocks.forEach((source, index) => {
			if (source.kind !== 'table') return;
			const block = resolveTableAutofit(source, width, measurer);
			const profile = nestedFrameProfile(block, block.widthPx ?? width);
			const painted =
				(block.widthPx ?? width) + (profile ? (profile.leftPx + profile.rightPx) / 2 : 0);
			const placement = nestedFloatPlacement(block.floating, width, painted);
			if (placement) beside.set(index, placement);
		});
	const placeBeside = (index: number, frameTop: number) => {
		const block = resolveTableAutofit(blocks[index] as LayoutTable, width, measurer);
		const frame = layOutFrame(block, beside.get(index)!.xPx, frameTop);
		taken.push(
			nestedFloatExclusion(
				block.floating!,
				frame.xPx ?? 0,
				frame.yPx,
				frame.widthPx ?? 0,
				frame.heightPx,
				block.id,
			),
		);
		floatBottom = Math.max(floatBottom, frame.yPx + frame.heightPx);
	};
	for (const [index, placement] of beside)
		if (placement.from === 'cell') placeBeside(index, top + placement.offsetYPx);
	for (let index = 0; index < blocks.length; index++) {
		const source = blocks[index]!;
		if (source.kind === 'paragraph') {
			if (starts && !starts.has(source.id)) continue;
			pendingParagraphs.push(source);
			continue;
		}
		const placement = beside.get(index);
		if (placement?.from === 'cell') continue;
		flushParagraphs();
		if (placement) {
			placeBeside(index, y + placement.offsetYPx);
			continue;
		}
		// A nested AutoFit table sizes its columns for the cell's content width.
		const block = resolveTableAutofit(source, width, measurer);
		const tableWidth = block.widthPx ?? width;
		const profile = nestedFrameProfile(block, tableWidth);
		const reserveBorders = profile !== undefined;
		if (!reserveBorders)
			note(
				'Nested table border occupancy is approximate for missing edges, non-solid or conflicting shared borders and changing row grids.',
			);
		const externalRight = profile ? (profile.leftPx + profile.rightPx) / 2 : 0;
		const paintedWidth = tableWidth + externalRight;
		const next = blocks.at(index + 1);
		const framePosition = block.floating;
		const anchored =
			!starts &&
			framePosition?.relativeFromV === 'paragraph' &&
			framePosition.relativeFromH === 'margin' &&
			!framePosition.alignH &&
			!framePosition.alignV &&
			framePosition.offsetYPx >= 0 &&
			paintedWidth + framePosition.distance.leftPx + framePosition.distance.rightPx >= width &&
			index + 2 === blocks.length &&
			next?.kind === 'paragraph' &&
			next.runs.every((run) => !run.text && !run.object && !run.breakAfter && !run.sourceLength) &&
			!next.floats?.length &&
			!next.footnotes?.length &&
			!next.borders &&
			!next.shading &&
			!next.textFrame &&
			!next.pageBreakBefore
				? { paragraph: next, frame: framePosition }
				: undefined;
		const topY = y;
		const offsetY = anchored?.frame.offsetYPx ?? 0;
		let x = anchored
			? anchored.frame.offsetXPx
			: block.alignment === 'center'
				? Math.max(0, (width - paintedWidth) / 2)
				: block.mirrored
					? block.alignment === 'right'
						? 0
						: width - paintedWidth - (block.indentPx ?? 0)
					: block.alignment === 'right'
						? Math.max(0, width - paintedWidth)
						: (block.indentPx ?? 0);
		if (
			sides &&
			framePosition?.relativeFromV === 'paragraph' &&
			(framePosition.relativeFromH === 'margin' || framePosition.relativeFromH === 'column') &&
			!framePosition.alignH &&
			!framePosition.alignV &&
			!block.indentPx
		) {
			const requested = framePosition.offsetXPx;
			// Keep room for Word's one-pixel clearance at the right edge. Its minimum cell
			// width gives the table's grid the full text width before applying the margins.
			const right = Math.max(0, width - paintedWidth) + sides.paddingRightPx - 1;
			const left = anchored ? Math.min(-sides.paddingLeftPx, requested) : -sides.paddingLeftPx;
			x = Math.max(left, Math.min(requested < 0 ? wordPdfBorderPx(requested) : requested, right));
		}
		const frame = layOutFrame(block, x, topY + offsetY);
		y = topY + frame.heightPx;
		if (frame.rows.length) {
			if (anchored) {
				// A float and its empty anchor share vertical space in the enclosing cell.
				const anchor = stackParagraphs([anchored.paragraph], width, measurer, note, topY);
				boxes.push(...anchor.boxes);
				y = Math.max(y + offsetY + anchored.frame.distance.bottomPx, anchor.heightPx);
				index++;
			}
		}
	}
	flushParagraphs();
	// Cell paragraphs can run in parallel across a nested row; shared split machinery expects y order.
	boxes.sort((a, b) => a.yPx - b.yPx);
	return { heightPx: Math.max(y, floatBottom), boxes, tables };
}
