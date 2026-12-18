import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { createWorkbook } from '../workbook';
import { createEditSession } from './session';

const vml = async (bytes: Uint8Array) => {
	const zip = await JSZip.loadAsync(bytes);
	const name = Object.keys(zip.files).find((f) => f.endsWith('.vml'));
	return name ? await zip.file(name)!.async('string') : '';
};

it('shows and hides notes as undoable steps that survive save and reopen', async () => {
	const workbook = createWorkbook({ sheets: ['A'] });
	const session = createEditSession(workbook);
	session.setComment(0, { row: 0, col: 0 }, 'One', 'Ana');
	session.setComment(0, { row: 2, col: 1 }, 'Two', 'Ana');
	session.setComment(0, { row: 4, col: 1 }, 'Thread', 'Ana', true);
	expect(await vml(await saveXlsx(workbook))).not.toContain('<x:Visible/>');

	expect(session.setNotesVisible(0, true, [{ row: 0, col: 0 }])).toBe(1);
	expect(session.setNotesVisible(0, true, [{ row: 0, col: 0 }])).toBe(0);
	expect(workbook.sheets[0]!.comments[0]!.noteBox?.visible).toBe(true);
	let bytes = await saveXlsx(workbook);
	expect((await vml(bytes)).match(/<x:Visible\/>/g)).toHaveLength(1);
	const back = await loadXlsx(bytes);
	expect(back.sheets[0]!.comments.map((c) => c.noteBox?.visible ?? false)).toEqual([
		true,
		false,
		false,
	]);

	// Show all skips threaded comments; it is one step.
	expect(session.setNotesVisible(0, true)).toBe(1);
	expect(workbook.sheets[0]!.comments[2]!.noteBox).toBeUndefined();
	session.undo();
	expect(workbook.sheets[0]!.comments[1]!.noteBox?.visible ?? false).toBe(false);
	expect(workbook.sheets[0]!.comments[0]!.noteBox?.visible).toBe(true);
	session.undo();
	expect(workbook.sheets[0]!.comments[0]!.noteBox?.visible ?? false).toBe(false);
	session.redo();
	session.redo();
	expect(session.setNotesVisible(0, false)).toBe(2);
	bytes = await saveXlsx(workbook);
	expect(await vml(bytes)).not.toContain('<x:Visible/>');
});
