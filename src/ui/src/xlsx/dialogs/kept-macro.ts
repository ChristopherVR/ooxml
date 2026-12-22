import type { KeptMacro, Workbook } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { keptMacroReason } from '../grid/macro-button';
import { showDialog } from './frame';

/** View > Assign Macro on an assignment this editor keeps but cannot change: what and why. */
export async function showKeptMacro(
	ctx: EditorContext,
	workbook: Workbook,
	macro: KeptMacro,
): Promise<void> {
	const line = (text: string) => {
		const p = ctx.host.ownerDocument.createElement('p');
		p.textContent = text;
		return p;
	};
	const body = [line(keptMacroReason(ctx, macro))];
	if (macro.link !== undefined) {
		const { externalLinksOf } = await import('ooxml-core/xlsx/links');
		const file = externalLinksOf(workbook)[macro.link - 1]?.target;
		if (file) body.push(line(ctx.t('Linked workbook: {file}', { file })));
	}
	await showDialog(ctx, { name: 'kept-macro', heading: 'Assign Macro', body, okLabel: null });
}
