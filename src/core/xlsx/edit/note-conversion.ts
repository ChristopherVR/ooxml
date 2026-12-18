import type { CellAddress } from '../address';
import { type EditContext, sheetAt } from './context';

/**
 * Review > Notes > Convert to Comments: every legacy note of the workbook (or of one sheet)
 * becomes a threaded comment with the same text and author; existing threads are untouched.
 * Returns how many notes were converted.
 */
export function convertNotesToComments(ctx: EditContext, only?: number): number {
	const sheets = ctx.workbook.sheets.flatMap((sheet, index) =>
		(only === undefined || only === index) && sheet.comments.some((c) => c.replies === undefined)
			? [index]
			: [],
	);
	if (!sheets.length) return 0;
	let count = 0;
	ctx.run(
		'Convert notes to comments',
		'annotations',
		sheets.map((sheet) => ({ kind: 'parts' as const, sheet, parts: ['comments' as const] })),
		() => {
			for (const index of sheets)
				for (const comment of ctx.workbook.sheets[index]?.comments ?? []) {
					if (comment.replies !== undefined) continue;
					comment.replies = [];
					count++;
				}
		},
		{ sheet: sheets[0] ?? 0 },
	);
	return count;
}

/**
 * Show/Hide Note and Show All Notes: sets the saved visibility of the legacy notes of one sheet
 * (the notes at `at`, or all of them). A note with no saved box gets an empty one, which the
 * writer places like a new note. Returns how many notes changed.
 */
export function setNotesVisible(
	ctx: EditContext,
	s: number,
	visible: boolean,
	at?: readonly CellAddress[],
): number {
	const sheet = sheetAt(ctx.workbook, s);
	const targets = sheet.comments.filter(
		(c) =>
			c.replies === undefined &&
			(c.noteBox?.visible ?? false) !== visible &&
			(!at || at.some((a) => a.row === c.address.row && a.col === c.address.col)),
	);
	if (!targets.length) return 0;
	ctx.run(
		visible ? 'Show note' : 'Hide note',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['comments'] }],
		() => {
			for (const note of targets) {
				if (note.noteBox) note.noteBox.visible = visible;
				else note.noteBox = { anchor: [], visible, move: true, size: true };
			}
		},
		{ sheet: s, ranges: targets.map((c) => ({ start: c.address, end: c.address })) },
	);
	return targets.length;
}
