// A comments part (`xl/commentsN.bin`, [MS-XLSB] 2.1.7.8): the authors, then each note's cell and
// text. Notes become the model's comments; their formatting runs and box geometry are not kept.
import type { Comment } from '../model';
import { RT } from './ids';
import { Cursor, onGrid, readRecords } from './records';
import { readRichStr } from './strings';

export function readComments(bytes: Uint8Array, part: string, maxRecords: number): Comment[] {
	const authors: string[] = [];
	const comments: Comment[] = [];
	let current: { author: string; row: number; col: number; text: string } | undefined;
	for (const record of readRecords(bytes, part, maxRecords)) {
		const cursor = new Cursor(record.data, part);
		if (record.type === RT.commentAuthor) authors.push(cursor.wide());
		else if (record.type === RT.beginComment) {
			const author = authors[cursor.u32()] ?? '';
			const range = cursor.rfx();
			current = onGrid(range) ? { author, row: range.r1, col: range.c1, text: '' } : undefined;
		} else if (record.type === RT.commentText && current)
			current.text = readRichStr(cursor, []).text;
		else if (record.type === RT.endComment && current) {
			comments.push({
				address: { row: current.row, col: current.col },
				author: current.author,
				text: current.text,
			});
			current = undefined;
		}
	}
	return comments;
}
