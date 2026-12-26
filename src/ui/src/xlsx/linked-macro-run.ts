import { resolveActiveContent } from 'ooxml-core/embedding';
import { linkedMacroOf, type KeptMacro } from 'ooxml-core/xlsx';
import { loadDialog } from './dialogs/on-demand';
import type { EditorCore } from './editor-core';
import { canEditNow, commitPending } from './host-workflows';

/** Whether a linked workbook may be opened for a macro now, and stay open. */
export const linkedMacrosAllowed = (core: EditorCore): boolean =>
	core.vba.enabled &&
	canEditNow(core) &&
	!core.collab.wanted &&
	!core.collab.busy &&
	resolveActiveContent(core.customizationInput?.activeContent).linkedMacros;

/**
 * What a click on an object with a macro of another workbook does; undefined when it must stay
 * inert. Only the click handler of a trusted event may call the result.
 */
export function linkedMacroRun(core: EditorCore, macro: KeptMacro): (() => void) | undefined {
	const workbook = core.workbook;
	if (!workbook || !linkedMacrosAllowed(core)) return undefined;
	const linked = linkedMacroOf(workbook, macro);
	if (!linked) return undefined;
	return () => {
		if (!commitPending(core) || core.workbook !== workbook || !linkedMacrosAllowed(core)) return;
		if (core.linkedMacros) return void core.linkedMacros.run(linked);
		void loadDialog(core.ctx, () => import('./linked-macros')).then((loaded) => {
			if (!loaded || core.workbook !== workbook || !linkedMacrosAllowed(core)) return;
			core.linkedMacros ??= new loaded.LinkedMacros(core);
			void core.linkedMacros.run(linked);
		});
	};
}
