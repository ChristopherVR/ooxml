// The dialogs whose code loads when one is first opened.
import type { EditorContext } from 'ooxml-core/xlsx/ui';

const loading = new WeakSet<EditorContext>();

/**
 * The code of a dialog, or undefined when it is not to be opened: another one is still loading (the
 * second click of a double click), Escape was pressed, or there is no connection to load it over.
 * Until it is here the editor holds the keyboard, or what is typed after Ctrl+K would go into the
 * active cell.
 */
export async function loadDialog<T>(
	ctx: EditorContext,
	load: () => Promise<T>,
): Promise<T | undefined> {
	if (loading.has(ctx)) return undefined;
	loading.add(ctx);
	const { host } = ctx;
	let stop: (event: KeyboardEvent) => void;
	const stopped = new Promise<undefined>((resolve) => {
		stop = (event) => {
			event.preventDefault();
			event.stopImmediatePropagation();
			if (event.key === 'Escape') resolve(undefined);
		};
		host.addEventListener('keydown', stop, true);
	});
	try {
		return await Promise.race([load(), stopped]);
	} catch (error) {
		console.warn('xlsx-editor: a dialog could not be loaded', error);
		ctx.toast(ctx.t('The dialog could not be loaded. Check your connection.'), 'error');
		return undefined;
	} finally {
		host.removeEventListener('keydown', stop!, true);
		loading.delete(ctx);
	}
}
