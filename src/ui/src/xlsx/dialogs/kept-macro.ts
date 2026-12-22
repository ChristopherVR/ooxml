import type { KeptMacro, Workbook } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { keptMacroReason } from '../grid/macro-button';
import { showDialog } from './frame';

/** What a kept assignment names and why it does not run, one paragraph each. */
export async function keptMacroLines(
	ctx: EditorContext,
	workbook: Workbook,
	macros: readonly KeptMacro[],
): Promise<HTMLElement[]> {
	const line = (text: string) => {
		const p = ctx.host.ownerDocument.createElement('p');
		p.textContent = text;
		return p;
	};
	const reasons = new Set<string>();
	for (const macro of macros) {
		reasons.add(keptMacroReason(ctx, macro));
		// The index counts the links of an OOXML workbook part; a binary book numbers its own.
		if (macro.link === undefined || workbook.format === 'xlsb') continue;
		const { externalLinksOf } = await import('ooxml-core/xlsx/links');
		const file = externalLinksOf(workbook)[macro.link - 1]?.target;
		if (file) reasons.add(ctx.t('Linked workbook: {file}', { file }));
	}
	return [...reasons].slice(0, 20).map(line);
}

/** View > Assign Macro on assignments that cannot be changed where they are. */
export async function showKeptMacro(
	ctx: EditorContext,
	workbook: Workbook,
	macros: readonly KeptMacro[],
): Promise<void> {
	const body = await keptMacroLines(ctx, workbook, macros);
	await showDialog(ctx, { name: 'kept-macro', heading: 'Assign Macro', body, okLabel: null });
}
