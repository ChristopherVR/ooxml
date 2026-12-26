// One macro runs at a time across the open workbook and the linked ones, and no file is written
// from the middle of one.
import type { Workbook } from 'ooxml-core/xlsx';
import { macrosIdle as idle, writeBetweenMacros as writeBetween } from '../vba/session/turns';
import type { EditorCore } from './editor-core';

/**
 * Until no macro of the workbook or of a linked one runs; undefined when none does. Ask again after
 * it: whatever waits too may have started one.
 */
export function macrosIdle(core: EditorCore): Promise<void> | undefined {
	return idle({ whenIdle: () => core.linkedMacros?.whenIdle() ?? core.vba.whenIdle() });
}

/** What `write` makes of `workbook` once no macro runs, and again when one ran meanwhile. */
export function writeBetweenMacros<T>(
	core: EditorCore,
	workbook: Workbook,
	write: () => Promise<T>,
): Promise<T> {
	const macros = {
		whenIdle: () => macrosIdle(core),
		get runs() {
			return core.vba.runs + (core.linkedMacros?.runs ?? 0);
		},
	};
	return writeBetween(macros, write, () => {
		if (core.workbook !== workbook) throw new Error('The workbook changed during save.');
		core.session?.calculation?.finish();
	});
}
