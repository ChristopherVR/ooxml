import { expect, it, vi } from 'vitest';
import { createWorkbook, formatAddress } from 'ooxml-core/xlsx';
import { reviewCommands } from './review';
import { createTestContext } from './test-support';

it('wraps note navigation, skips threads, and keeps Show All Notes per sheet', async () => {
	const workbook = createWorkbook({ sheets: ['Sheet1', 'Sheet2'] });
	const scrollTo = vi.fn();
	const ctx = createTestContext(workbook, { grid: { scrollTo } });
	ctx.commands.registerAll(reviewCommands());
	const previous = 'review.previous-note';
	const next = 'review.next-note';
	const show = 'review.show-all-notes';
	const checked = () => ctx.commands.get(show)?.checked?.(ctx);
	const selected = () => formatAddress(ctx.selection.get().active);
	const session = ctx.session()!;
	session.setComment(0, { row: 2, col: 1 }, 'Thread', 'Ana', true);
	expect(ctx.commands.isEnabled(next)).toBe(false);
	expect(ctx.commands.isEnabled(show)).toBe(false);
	session.setComment(0, { row: 1, col: 1 }, 'First note', 'Ben');
	session.setComment(0, { row: 5, col: 3 }, 'Last note', 'Ben');
	await ctx.commands.run(previous);
	expect(selected()).toBe('D6');
	expect(scrollTo).toHaveBeenLastCalledWith({ row: 5, col: 3 });
	await ctx.commands.run(next);
	expect(selected()).toBe('B2');
	await ctx.commands.run(next);
	expect(selected()).toBe('D6');
	await ctx.commands.run(show);
	expect(checked()).toBe(true);
	ctx.setActiveSheet(1);
	expect(checked()).toBe(false);
	expect(ctx.commands.isEnabled(previous)).toBe(false);
	ctx.setActiveSheet(0);
	expect(checked()).toBe(true);
	await ctx.commands.run(show);
	expect(checked()).toBe(false);
});

it('edits, deletes, pins and converts notes without touching threads', async () => {
	const workbook = createWorkbook({ sheets: ['Sheet1'] });
	const ctx = createTestContext(workbook, { grid: {} });
	ctx.commands.registerAll(reviewCommands());
	const session = ctx.session()!;
	const run = (id: string) => ctx.commands.run(id);
	const on = (id: string) => ctx.commands.isEnabled(id);
	expect(on('review.edit-note')).toBe(false);
	expect(on('review.convert-to-comments')).toBe(false);
	session.setComment(0, { row: 0, col: 0 }, 'A note', 'Ana');
	session.setComment(0, { row: 1, col: 0 }, 'A thread', 'Ben', true);
	expect(on('review.edit-note')).toBe(true);
	expect(on('review.show-hide-note')).toBe(true);
	expect(on('review.convert-to-comments')).toBe(true);
	await run('review.show-hide-note');
	expect(ctx.commands.get('review.show-hide-note')?.checked?.(ctx)).toBe(true);
	await run('review.show-hide-note');
	expect(ctx.commands.get('review.show-hide-note')?.checked?.(ctx)).toBe(false);
	ctx.select('A2');
	expect(on('review.edit-note')).toBe(false);
	expect(on('review.delete-note')).toBe(false);
	ctx.select('A1:A2');
	await run('review.delete-note');
	expect(workbook.sheets[0]!.comments.map((c) => c.text)).toEqual(['A thread']);
	expect(on('review.convert-to-comments')).toBe(false);
});

it('does not convert notes on sheets whose objects are protected', async () => {
	const workbook = createWorkbook({ sheets: ['Open', 'Locked'] });
	const ctx = createTestContext(workbook, { grid: {} });
	ctx.commands.registerAll(reviewCommands());
	ctx.session()!.setComment(1, { row: 0, col: 0 }, 'Held note', 'Ana');
	workbook.sheets[1]!.protection = { sheet: true } as never;
	await ctx.commands.run('review.convert-to-comments');
	expect(workbook.sheets[1]!.comments[0]!.replies).toBeUndefined();
	expect(ctx.toasts.map((t) => t.message)).toEqual([
		'Notes on protected sheets were not converted: Locked.',
	]);
});

it('saves Show/Hide Note and Show All Notes in the workbook, undoably', async () => {
	const workbook = createWorkbook({ sheets: ['Sheet1'] });
	const ctx = createTestContext(workbook, { grid: {} });
	ctx.commands.registerAll(reviewCommands());
	const session = ctx.session()!;
	session.setComment(0, { row: 0, col: 0 }, 'One', 'Ana');
	session.setComment(0, { row: 3, col: 0 }, 'Two', 'Ana');
	const shown = () => workbook.sheets[0]!.comments.map((c) => c.noteBox?.visible ?? false);
	await ctx.commands.run('review.show-hide-note');
	expect(shown()).toEqual([true, false]);
	await ctx.commands.run('review.show-all-notes');
	expect(shown()).toEqual([true, true]);
	expect(ctx.commands.get('review.show-all-notes')?.checked?.(ctx)).toBe(true);
	await ctx.commands.run('review.show-all-notes');
	expect(shown()).toEqual([false, false]);
	session.undo();
	expect(shown()).toEqual([true, true]);
	session.undo();
	expect(shown()).toEqual([true, false]);
	expect(ctx.commands.get('review.show-hide-note')?.checked?.(ctx)).toBe(true);
});

it('only pins notes for viewing on a sheet whose objects are protected', async () => {
	const workbook = createWorkbook({ sheets: ['Sheet1'] });
	const ctx = createTestContext(workbook, { grid: {} });
	ctx.commands.registerAll(reviewCommands());
	ctx.session()!.setComment(0, { row: 0, col: 0 }, 'One', 'Ana');
	workbook.sheets[0]!.protection = { sheet: true } as never;
	await ctx.commands.run('review.show-hide-note');
	expect(workbook.sheets[0]!.comments[0]!.noteBox).toBeUndefined();
	expect(ctx.commands.get('review.show-hide-note')?.checked?.(ctx)).toBe(true);
});

it('hides a note that was pinned while the sheet was protected', async () => {
	const workbook = createWorkbook({ sheets: ['Sheet1'] });
	const ctx = createTestContext(workbook, { grid: {} });
	ctx.commands.registerAll(reviewCommands());
	ctx.session()!.setComment(0, { row: 0, col: 0 }, 'One', 'Ana');
	workbook.sheets[0]!.protection = { sheet: true } as never;
	await ctx.commands.run('review.show-hide-note');
	delete workbook.sheets[0]!.protection;
	await ctx.commands.run('review.show-hide-note');
	expect(workbook.sheets[0]!.comments[0]!.noteBox?.visible ?? false).toBe(false);
	expect(ctx.commands.get('review.show-hide-note')?.checked?.(ctx)).toBe(false);
});
