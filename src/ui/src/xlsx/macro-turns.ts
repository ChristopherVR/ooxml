// One macro runs at a time across the open workbook and the linked ones, and no file is written
// from the middle of one.
import type { Workbook } from 'ooxml-core/xlsx';
import type { EditorCore } from './editor-core';

/**
 * Until no macro of the workbook or of a linked one runs; undefined when none does. Ask again after
 * it: whatever waits too may have started one.
 */
export function macrosIdle(core: EditorCore): Promise<void> | undefined {
	return (core.linkedMacros?.whenIdle() ?? core.vba.whenIdle())?.then(() => macrosIdle(core));
}

/**
 * What `write` makes of `workbook` once no macro runs, and again when one ran meanwhile. A macro ends
 * by itself, at its time limit or with its file, so this ends too.
 */
export async function writeBetweenMacros<T>(
	core: EditorCore,
	workbook: Workbook,
	write: () => Promise<T>,
): Promise<T> {
	const runs = () => core.vba.runs + (core.linkedMacros?.runs ?? 0);
	for (;;) {
		for (let running = macrosIdle(core); running; running = macrosIdle(core)) {
			await running;
			if (core.workbook !== workbook) throw new Error('The workbook changed during save.');
			core.session?.calculation?.finish();
		}
		const before = runs();
		const written = await write();
		if (runs() === before) return written;
	}
}
