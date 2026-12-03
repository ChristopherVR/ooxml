import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { createWorkbook } from '../workbook';
import { createEditSession } from './session';

it('converts legacy notes to threaded comments, undoes, and round-trips', async () => {
	const workbook = createWorkbook({ sheets: ['A', 'B'] });
	const session = createEditSession(workbook);
	session.setComment(0, { row: 0, col: 0 }, 'Note one', 'Ana');
	session.setComment(1, { row: 2, col: 1 }, 'Note two', 'Ben');
	session.setComment(1, { row: 3, col: 1 }, 'Thread', 'Cy', true);
	expect(session.convertNotesToComments(0)).toBe(1);
	expect(workbook.sheets[1]!.comments[0]!.replies).toBeUndefined();
	expect(session.convertNotesToComments()).toBe(1);
	expect(session.convertNotesToComments()).toBe(0);
	session.undo();
	expect(workbook.sheets[1]!.comments[0]!.replies).toBeUndefined();
	expect(workbook.sheets[0]!.comments[0]!.replies).toEqual([]);
	session.redo();
	const bytes = await saveXlsx(workbook);
	const zip = await JSZip.loadAsync(bytes);
	expect(Object.keys(zip.files).filter((f) => f.includes('threadedComment')).length).toBe(2);
	const back = await loadXlsx(bytes);
	expect(back.sheets[0]!.comments[0]).toMatchObject({
		text: 'Note one',
		author: 'Ana',
		replies: [],
	});
	expect(back.sheets[1]!.comments.map((c) => c.text)).toEqual(['Note two', 'Thread']);
});
