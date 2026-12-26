/**
 * What follows a slide show that something went on beside: wait for the show's own questions, and
 * bring the focus back.
 *
 * @module coach/after-show
 */
import { hasOpenDialog } from '../live/editor-busy';
import { focusSlidePane } from '../render/slide-keyboard-focus';

/** How long a question after the show may take to come up, ms. */
const ASK_MS = 200;

/** The show may have asked what to do with its ink: other dialogs come after the answer. */
export async function questionsAnswered(page: Document, signal: AbortSignal): Promise<void> {
	do {
		await new Promise((resolve) => setTimeout(resolve, ASK_MS));
	} while (!signal.aborted && hasOpenDialog(page));
}

/** A Record command with nothing left to do is disabled, and takes the focus with it: move it on. */
export function keepRecordFocus(host: HTMLElement): void {
	const { body, defaultView } = host.ownerDocument;
	defaultView?.setTimeout(() => {
		if (body.ownerDocument.activeElement === body)
			focusRibbonCommand(host, 'record.record.fromBeginning');
	}, 50);
}

/**
 * A slide show may have built the ribbon anew, so the focus goes back to the command by its name, or
 * to the slide where another tab is open now.
 */
export function focusRibbonCommand(root: HTMLElement, id: string): void {
	const command = root
		.querySelector(`[data-ribbon-control="${id}"]`)
		?.shadowRoot?.querySelector('button');
	command?.focus();
	if (!command?.matches(':focus')) focusSlidePane(root);
}
