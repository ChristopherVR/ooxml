import {
	canReplaceMacro,
	drawingMacro,
	keptMacro,
	type DrawingObject,
	type EditSession,
} from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { field, select } from './fields';
import { showDialog } from './frame';
import { keptMacroLines, showKeptMacro } from './kept-macro';

/** The list's value for an assignment that stays as the file has it: never a procedure name. */
const KEEP = '!keep';

/** Assigning a procedure never runs it. Preserve the original spelling until the user changes it. */
export async function openButtonMacro(
	ctx: EditorContext,
	session: EditSession,
	sheet: number,
	index: number,
	button: DrawingObject,
) {
	const kept = canReplaceMacro(button) ? keptMacro(button) : undefined;
	const original = kept ? KEEP : drawingMacro(button);
	if (original === undefined) return;
	const lines = kept ? await keptMacroLines(ctx, session.workbook, [kept]) : [];
	// Clearing needs no project here, but a binary workbook only saves the change with one.
	const clearOnly = !!kept && session.workbook.format !== 'xlsb';
	const available = () => ctx.buttonMacros?.() ?? (clearOnly ? [] : undefined);
	const names = available();
	if (!names && kept) return showKeptMacro(ctx, session.workbook, [kept]);
	if (!names) {
		ctx.toast(ctx.t('Enable macros in this workbook before assigning a macro.'), 'warning');
		return;
	}
	const choices: [string, string][] = [['', ctx.t('(None)')]];
	if (kept) choices.unshift([KEEP, kept.name]);
	else if (original && !names.includes(original)) choices.push([original, original]);
	for (const name of names) choices.push([name, name]);
	const list = select(ctx, choices, original, true);
	list.size = Math.min(12, Math.max(3, choices.length));
	return showDialog(ctx, {
		name: 'assign-macro',
		heading: 'Assign Macro',
		body: [...lines, field(ctx, 'Macro name:', list)],
		opened: () => list.focus(),
		submit: () => {
			if (list.value === original) return true;
			const live = available();
			if (
				!live ||
				ctx.readOnly() ||
				ctx.collaborationActive?.() ||
				ctx.host.hasAttribute('disable-macros') ||
				ctx.session() !== session ||
				ctx.activeSheet() !== sheet ||
				session.workbook.sheets[sheet]?.drawings[index] !== button ||
				(list.value && (!names.includes(list.value) || !live.includes(list.value)))
			)
				throw new Error(ctx.t('The macro assigned to this drawing is unavailable.'));
			session.assignDrawingMacro(sheet, index, list.value || null);
			return true;
		},
	});
}
