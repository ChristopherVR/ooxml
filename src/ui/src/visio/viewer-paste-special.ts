import { editErrorMessage, loadModule } from 'ooxml-core/visio/ui';
import { canEditDiagram, type ViewerController, type ViewerState } from './controller';
import type { PasteSpecialDialog } from './paste-special-dialog';
import type { RibbonCommand } from './ribbon-parts';
import type { ViewerInlineText } from './viewer-inline-text';

/** Home > Clipboard > Paste Special. The dialog loads when it is first opened. */
export class ViewerPasteSpecial {
	#dialog: PasteSpecialDialog | undefined;
	/** Counts closings: a dialog still loading then does not open. */
	#closed = 0;
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
		private readonly pasteShapes: () => Promise<void>,
		private readonly inlineText: () => ViewerInlineText | undefined,
	) {}
	#reason(state: ViewerState): string | undefined {
		if (!canEditDiagram(state)) return 'Open a .vsdx file to paste.';
		if (state.loading || state.edit.busy) return 'Wait for the current edit to finish.';
		if (!state.document?.pages[state.pageIndex]) return 'Open a page first.';
		if (typeof this.root.ownerDocument.defaultView?.navigator.clipboard?.readText !== 'function')
			return 'This browser does not let the page read the clipboard.';
		return undefined;
	}
	async open(): Promise<void> {
		let reason = this.#reason(this.controller.state);
		const closed = this.#closed;
		if (!reason && !this.#dialog)
			try {
				const { PasteSpecialDialog: Dialog } = await loadModule(
					() => import('./paste-special-dialog'),
				);
				if (closed !== this.#closed || this.controller.destroyed) return;
				this.#dialog ??= new Dialog(
					this.root,
					this.controller,
					this.announce,
					this.pasteShapes,
					this.inlineText,
				);
				// The drawing can have changed or gone while the dialog was loading.
				reason = this.#reason(this.controller.state);
			} catch (error) {
				reason = editErrorMessage(error);
			}
		if (reason) this.announce(`Paste Special: ${reason}`);
		else this.#dialog!.show();
	}
	render(state: ViewerState): void {
		const reason = this.#reason(state);
		const command = this.root.querySelector<RibbonCommand>('[command="paste-special"]');
		if (command) {
			command.disabled = reason !== undefined;
			command.title = reason
				? `Paste Special...: ${reason}`
				: 'Paste Special...: paste as Visio shapes, text or a picture.';
		}
		if (reason && !state.edit.busy && this.#dialog?.dialog.open) this.#dialog.dialog.close();
	}
	close(): void {
		this.#closed++;
		if (this.#dialog?.dialog.open) this.#dialog.dialog.close();
	}
}
