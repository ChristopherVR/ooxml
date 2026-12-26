import type { LinkedWorkbookFile } from 'ooxml-core/embedding';
import type { LinkedMacro } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { el, text } from './fields';
import { showDialog } from './frame';
import { pickLinkFile } from './inspect-link';
import { callProvider } from './provider-call';

/** What the question is about, one term and value a line. */
function facts(ctx: EditorContext, rows: readonly (readonly [string, string])[]): HTMLElement {
	const list = el(ctx, 'dl', 'xve-facts');
	for (const [label, value] of rows) {
		const term = el(ctx, 'dt');
		term.textContent = ctx.t(label);
		// The values come from the file: shown whole, and never reordering the text around them.
		const shown = el(ctx, 'dd');
		shown.dir = 'auto';
		shown.textContent = value;
		list.append(term, shown);
	}
	return list;
}

/**
 * Asks before a linked workbook is opened for one of its macros, then gets the file from the host
 * or, without a host provider, from the user. Undefined when the user cancelled.
 */
export async function askLinkedWorkbook(
	ctx: EditorContext,
	macro: LinkedMacro,
): Promise<LinkedWorkbookFile | undefined> {
	const provider = ctx.dataSources?.()?.linkedWorkbooks;
	const closed = new AbortController();
	const status = text(ctx, provider ? '' : 'You choose the file in the next step.');
	status.setAttribute('role', 'status');
	let dialog: HTMLElement | undefined;
	try {
		return await showDialog<LinkedWorkbookFile>(
			ctx,
			{
				name: 'linked-macro',
				heading: 'Open Linked Workbook',
				okLabel: 'Open',
				body: [
					text(
						ctx,
						'This macro is in another workbook, which must be opened before the macro can run. Open it only if you trust its source.',
						'',
					),
					facts(ctx, [
						['Macro name:', macro.procedure],
						['Workbook:', macro.file],
						['Link address:', macro.target],
					]),
					status,
				],
				// Enter that is still held from the button must not confirm the question.
				opened: () =>
					dialog
						?.querySelector<HTMLElement>('.xve-dialog-footer .xve-btn:not(.xve-btn-primary)')
						?.focus(),
				submit: async () => {
					if (!provider) return pickLinkFile(ctx, macro.link);
					status.textContent = ctx.t('Loading');
					try {
						const file = await callProvider(
							(signal) =>
								provider.resolve({
									target: macro.target,
									index: macro.index,
									purpose: 'macro',
									signal,
								}),
							undefined,
							closed.signal,
						);
						if (file) return file;
					} catch (error) {
						// The host's own text could be anything; the reader gets the plain reason.
						if (!closed.signal.aborted)
							console.warn('xlsx-editor: a linked workbook could not be resolved', error);
					}
					status.textContent = ctx.t('Error: the source could not be found.');
					return undefined;
				},
			},
			(open) => (dialog = open.element),
		);
	} finally {
		closed.abort();
	}
}
