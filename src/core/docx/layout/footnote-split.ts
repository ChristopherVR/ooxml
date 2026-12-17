import { noteBoxes, type LayoutBlockBox, type LayoutFootnoteBox } from './result';

/** Split at a complete line or table row boundary, retaining the note's source ranges. */
export function splitNote(
	note: LayoutFootnoteBox,
	budget: number,
	controlWidows = true,
): {
	before?: LayoutFootnoteBox;
	after?: LayoutFootnoteBox;
} {
	if (note.heightPx <= budget + 1e-6) return { before: note };
	const before: LayoutBlockBox[] = [];
	const after: LayoutBlockBox[] = [];
	let origin: number | undefined;
	const sourceTokenStarts = { ...note.sourceTokenStarts };
	const sourceTokenOffsets = { ...note.sourceTokenOffsets };
	const sourceRowStarts = { ...note.sourceRowStarts };
	for (const block of note.blocks ?? note.paragraphs) {
		if (origin !== undefined) {
			after.push({ ...block, yPx: block.yPx - origin });
			continue;
		}
		if (block.yPx + block.heightPx <= budget + 1e-6) {
			before.push(block);
			continue;
		}
		if (block.kind === 'table') {
			const split = block.rows.findIndex(
				(row) => block.yPx + row.yPx + row.heightPx > budget + 1e-6,
			);
			const tailAt = Math.max(0, split);
			const offset = block.rows[tailAt]?.yPx ?? 0;
			if (tailAt > 0) {
				before.push({ ...block, heightPx: offset, rows: block.rows.slice(0, tailAt) });
				sourceRowStarts[block.blockId] = (sourceRowStarts[block.blockId] ?? 0) + tailAt;
			}
			origin = block.yPx + offset;
			after.push({
				...block,
				yPx: 0,
				heightPx: block.heightPx - offset,
				rows: block.rows.slice(tailAt).map((row) => ({ ...row, yPx: row.yPx - offset })),
			});
			continue;
		}
		const paragraph = block;
		let count = paragraph.lines.filter(
			(line) => paragraph.yPx + line.yPx + line.heightPx <= budget + 1e-6,
		).length;
		// Widow and orphan control leaves at least two lines of the paragraph on each page (Word 16).
		if (controlWidows && paragraph.widowControl && count < paragraph.lines.length) {
			if (paragraph.lines.length - count === 1) count--;
			if (count === 1) count = 0;
		}
		const head = paragraph.lines.slice(0, count);
		const tail = paragraph.lines.slice(count);
		if (head.length) {
			const bottom = head.at(-1)!.yPx + head.at(-1)!.heightPx;
			before.push({ ...paragraph, heightPx: bottom, lines: head });
		}
		if (head.length && !tail.length) {
			origin = paragraph.yPx + paragraph.heightPx;
			continue;
		}
		const first = tail[0];
		const line = head.at(-1);
		if (line?.nextToken !== undefined) {
			sourceTokenStarts[paragraph.blockId] = line.nextToken;
			if (line.nextTokenOffset) sourceTokenOffsets[paragraph.blockId] = line.nextTokenOffset;
			else delete sourceTokenOffsets[paragraph.blockId];
		}
		origin = paragraph.yPx + (first?.yPx ?? 0);
		after.push({
			...paragraph,
			yPx: 0,
			heightPx: Math.max(0, paragraph.heightPx - (first?.yPx ?? 0)),
			lines: tail.map((line) => ({ ...line, yPx: line.yPx - (first?.yPx ?? 0) })),
		});
	}
	if (!before.length) return { after: note };
	// Every line fits and only the last paragraph's space after reaches past the budget: Word keeps
	// that space in the note area rather than splitting a note with nothing left to continue.
	if (!after.length) return { before: note };
	const last = before.at(-1)!;
	return {
		before: { ...note, heightPx: last.yPx + last.heightPx, ...remainingBoxes(before) },
		...(after.length
			? {
					after: {
						...note,
						yPx: 0,
						heightPx: Math.max(0, note.heightPx - (origin ?? 0)),
						...remainingBoxes(after),
						continued: true,
						sourceTokenStarts,
						...(Object.keys(sourceRowStarts).length ? { sourceRowStarts } : {}),
						...(note.sourceTokenOffsets || Object.keys(sourceTokenOffsets).length
							? { sourceTokenOffsets }
							: {}),
					},
				}
			: {}),
	};

	function remainingBoxes(blocks: LayoutBlockBox[]) {
		const story = noteBoxes(blocks);
		return note.blocks ? story : { paragraphs: story.paragraphs };
	}
}
