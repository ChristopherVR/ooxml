/**
 * `capabilities.copy` off: nothing leaves the workbook. The grid's own clipboard refuses
 * (`clipboard.ts`); this gate covers every other field of the editor that shows cell content and
 * copies natively (the formula bar, dialogs, panes), and drags of selected text out of them.
 */
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { hasOwnClipboard, refuseDragOut } from '../embedding/own-clipboard';
import { customizationOf } from './customization';

/** The editor's own drags (a PivotTable field): ids for a drop inside the editor. */
const editorDrag = (type: string) => type.startsWith('application/x-xve-');

export function attachCopyGate(host: HTMLElement, ctx: EditorContext): void {
	const hidden = (cut: boolean) =>
		customizationOf(ctx).commands.has(cut ? 'edit.cut' : 'edit.copy');
	// The capture phase reaches the host before any field inside it.
	for (const type of ['copy', 'cut'] as const)
		host.addEventListener(
			type,
			(event) => {
				if (!hidden(type === 'cut') || hasOwnClipboard(event)) return;
				event.preventDefault();
				event.stopPropagation();
			},
			true,
		);
	host.addEventListener('dragstart', (event) => {
		if (hidden(false) && !hasOwnClipboard(event)) refuseDragOut(event, editorDrag);
	});
}
