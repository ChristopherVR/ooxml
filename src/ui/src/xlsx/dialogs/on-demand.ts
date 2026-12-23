// The dialogs whose code loads when one is first opened.
import type { EditorContext } from 'ooxml-core/xlsx/ui';

/** How to give up the dialog that is loading for an editor. */
const loading = new WeakMap<EditorContext, () => void>();
/** A load that takes longer than this is told to screen readers. */
const MOMENT_MS = 800;

/**
 * The code of a dialog, or undefined when it is not to be opened: another one was asked for since
 * (the second click of a double click asks for the same one), Escape was pressed, or the code could
 * not be loaded. Until it is here the editor holds the keyboard, or what is typed after Ctrl+K would
 * go into the active cell.
 */
export async function loadDialog<T>(
	ctx: EditorContext,
	load: () => Promise<T>,
): Promise<T | undefined> {
	loading.get(ctx)?.();
	const { host, root } = ctx;
	let giveUp!: () => void;
	const stopped = new Promise<undefined>((resolve) => {
		giveUp = () => resolve(undefined);
	});
	const hold = (event: KeyboardEvent) => {
		event.preventDefault();
		event.stopImmediatePropagation();
		if (event.key === 'Escape') giveUp();
	};
	host.addEventListener('keydown', hold, true);
	loading.set(ctx, giveUp);
	const status = host.ownerDocument.createElement('div');
	status.className = 'xg-live';
	status.setAttribute('role', 'status');
	root.append(status);
	const slow = setTimeout(() => (status.textContent = ctx.t('Loading')), MOMENT_MS);
	try {
		return await Promise.race([load(), stopped]);
	} catch (error) {
		console.warn('xlsx-editor: a dialog could not be loaded', error);
		// A browser can keep a failed load until the page is loaded again (whatwg/html#10327).
		ctx.toast(
			ctx.t(
				'The dialog could not be loaded. Check your connection and try again, or save your work and reload the page.',
			),
			'error',
		);
		return undefined;
	} finally {
		clearTimeout(slow);
		status.remove();
		host.removeEventListener('keydown', hold, true);
		if (loading.get(ctx) === giveUp) loading.delete(ctx);
	}
}
