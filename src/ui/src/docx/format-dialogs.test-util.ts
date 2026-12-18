import { expect, vi } from 'vitest';
import type { FormatDialogKind, FormatDialogs } from './format-dialogs';

/** Opens `kind` and waits for the module it loads on first open, so its fields can be read. */
export async function openLoaded(
	dialogs: FormatDialogs,
	kind: FormatDialogKind,
	opener?: HTMLElement,
): Promise<void> {
	dialogs.open(kind, opener);
	const place = dialogs['dialogs'][kind].element;
	await vi.waitFor(() => expect(place.firstElementChild).not.toBeNull(), { timeout: 5000 });
}
