// A dialog built on first open from a module loaded then, so an editor that never opens it never
// downloads it (the chart dialogs bring the chart picker, the data sheet and the ChartEx options).
// While it loads it counts as open: closing it (Escape, Close All, another dialog) cancels the
// open, a second open is ignored, and a load that fails is reported instead of opening later.
import type { FormatDialog } from './font-dialog';
import type { EditorLocale } from './localization';

/** A dialog whose `open` takes `Args`: the control that opened it, or what it is about. */
type DialogOf<Args extends unknown[]> = Omit<FormatDialog, 'open'> & { open(...args: Args): void };

export function lazyDialog<Args extends unknown[]>(
	load: () => Promise<DialogOf<Args>>,
	failed?: (error: Error) => void,
): DialogOf<Args> {
	// Its place among the dialogs; the real dialog's element goes inside once it is built.
	const element = document.createElement('div');
	element.style.display = 'contents';
	let real: DialogOf<Args> | undefined;
	let loading: Promise<DialogOf<Args>> | undefined;
	let locale: EditorLocale | undefined;
	/** The open waiting for the module; cleared by close. */
	let pending: object | undefined;
	const get = () =>
		(loading ??= load().then(
			(dialog) => {
				real = dialog;
				element.append(dialog.element);
				if (locale) dialog.setLocale(locale);
				return dialog;
			},
			(cause: unknown) => {
				// Tried again on the next open.
				loading = undefined;
				throw cause;
			},
		));
	return {
		element,
		open(...args) {
			if (real) {
				real.open(...args);
				return;
			}
			if (pending) return;
			const token = (pending = {});
			get().then(
				(dialog) => {
					if (pending !== token) return;
					pending = undefined;
					// The editor was removed from the page while the module loaded.
					if (!element.isConnected) return;
					dialog.open(...args);
				},
				(cause: unknown) => {
					if (pending !== token) return;
					pending = undefined;
					failed?.(cause instanceof Error ? cause : new Error(String(cause)));
				},
			);
		},
		close() {
			pending = undefined;
			real?.close();
		},
		setLocale(value) {
			locale = value;
			real?.setLocale(value);
		},
		get isOpen() {
			return pending !== undefined || (real?.isOpen ?? false);
		},
	};
}
