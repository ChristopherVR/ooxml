import { placeTable } from './flow-table';
import type { LayoutBlock, LayoutNote, LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';
import { widowControlEnabled } from './keep-rules';
import { PageCursor } from './page-cursor';
import { noteBoxes, type LayoutFootnoteBox, type LayoutParagraphBox } from './result';
import { stackParagraphs } from './table-layout';
import type { TokenPosition } from './text-breaks';

/** Measure the note story in a column, leaving physical page breaks to the footnote flow. */
export function layoutFootnoteStory(
	note: LayoutNote,
	widthPx: number,
	measurer: TextMeasurer,
	report: (message: string) => void,
	starts?: ReadonlyMap<string, TokenPosition>,
): LayoutFootnoteBox {
	const stackOf = (paragraphs: LayoutParagraph[]) =>
		stackParagraphs(
			paragraphs,
			widthPx,
			measurer,
			report,
			0,
			starts,
			undefined,
			note.addParagraphSpacing,
		);
	if (!note.blocks) {
		const stack = stackOf(note.paragraphs);
		const paragraphs = markWidowControl(stack.boxes, note.paragraphs);
		return { id: note.id, yPx: 0, heightPx: stack.heightPx, paragraphs };
	}
	const cursor = new PageCursor(
		[],
		{
			widthPx,
			heightPx: Number.POSITIVE_INFINITY,
			marginTopPx: 0,
			marginRightPx: 0,
			marginBottomPx: 0,
			marginLeftPx: 0,
		},
		{ count: 1, gapPx: 0 },
	);
	let pending: LayoutParagraph[] = [];
	const flush = () => {
		if (!pending.length) return;
		const stack = stackOf(pending);
		let position = 0;
		for (const [index, paragraph] of markWidowControl(stack.boxes, pending).entries()) {
			const next = stack.boxes[index + 1]?.yPx ?? stack.heightPx;
			cursor.place(paragraph, next - position, paragraph.yPx - position);
			position = next;
		}
		pending = [];
	};
	for (const block of note.blocks) {
		if (block.kind === 'paragraph') {
			pending.push(block);
			continue;
		}
		flush();
		// Tables participate in the note's measured height even when the source has an anchor.
		const { floating: _floating, ...table } = block;
		placeTable(cursor, table, measurer, report);
	}
	flush();
	return {
		id: note.id,
		yPx: 0,
		heightPx: cursor.usedColumnHeightPx,
		...noteBoxes(cursor.column.blocks),
	};
}

function markWidowControl(
	boxes: LayoutParagraphBox[],
	paragraphs: readonly LayoutParagraph[],
): LayoutParagraphBox[] {
	const controlled = new Set(
		paragraphs.filter((paragraph) => widowControlEnabled(paragraph.widowControl)).map((p) => p.id),
	);
	return boxes.map((box) => (controlled.has(box.blockId) ? { ...box, widowControl: true } : box));
}

/** Resolve source blocks that are still visible in a continued note. */
export function remainingNoteBlocks(
	source: LayoutBlock[],
	box: LayoutFootnoteBox,
	paragraphs: Map<string, LayoutParagraph>,
): LayoutBlock[] {
	const ids = new Set(box.blocks?.map((block) => block.blockId));
	return source.flatMap<LayoutBlock>((block) => {
		if (!ids.has(block.id)) return [];
		if (block.kind === 'table') {
			const first = box.sourceRowStarts?.[block.id] ?? 0;
			return [{ ...block, rows: block.rows.slice(first) }];
		}
		const paragraph = paragraphs.get(block.id);
		return paragraph ? [paragraph] : [];
	});
}
