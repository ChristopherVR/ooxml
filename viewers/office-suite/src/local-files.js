/**
 * Files the user picks or drops, together with what reaches each of them on disk again (a browser
 * file handle, or a path the desktop app's own dialog returned). A browser without the File System
 * Access API (Firefox, Safari) keeps the plain file input, whose files cannot be written back.
 *
 * The start screen uses this module before the workspace loads, so it imports nothing up front.
 */
const isDesktop = () => Boolean(globalThis.window?.__TAURI_INTERNALS__);

/** Whether a document can be saved back to the file it was opened from. */
export const canLinkFiles = () =>
	isDesktop() ||
	(typeof globalThis.window?.showOpenFilePicker === 'function' &&
		typeof globalThis.window.showSaveFilePicker === 'function');

const targets = new WeakMap();
const chosen = [];

export const rememberTarget = (file, target) => targets.set(file, target);
/** What reaches `file` on disk, or undefined. A dropped file's handle can still be on its way. */
export const targetOf = async (file) => targets.get(file);

/**
 * Opens the picker that remembers its files. Call it from the click itself. Resolves with the
 * files, an empty list when the user cancels, or null when only the file input can be used.
 */
export async function pickLocalFiles(accept) {
	if (!canLinkFiles()) return null;
	if (isDesktop()) return (await import('./disk-target.js')).pickNativeFiles();
	let handles;
	try {
		handles = await window.showOpenFilePicker({
			multiple: true,
			types: [{ accept: { 'application/octet-stream': accept.split(',') } }],
		});
	} catch (error) {
		// Embedding pages and policies can refuse this picker while the file input still works.
		return error?.name === 'AbortError' ? [] : null;
	}
	const files = await Promise.all(handles.map((handle) => handle.getFile())).catch((cause) => {
		throw new Error('Could not read a selected file. Choose it again.', { cause });
	});
	files.forEach((file, index) => rememberTarget(file, { type: 'browser', handle: handles[index] }));
	return files;
}

/**
 * The files of a drop. The browser hands out handles only during the event itself, so call this
 * before anything is awaited.
 */
export function droppedFiles(transfer) {
	const files = [...transfer.files];
	if (!canLinkFiles() || isDesktop()) return files;
	const items = [...(transfer.items ?? [])].filter((item) => item.kind === 'file');
	if (items.length !== files.length) return files;
	items.forEach((item, index) => {
		const handle = item.getAsFileSystemHandle?.();
		if (!handle) return;
		rememberTarget(
			files[index],
			handle.then(
				(found) => (found?.kind === 'file' ? { type: 'browser', handle: found } : undefined),
				() => undefined,
			),
		);
	});
	return files;
}

/** Files chosen on the start screen wait here for the workspace, which loads after the choice. */
export const chooseAtStart = (files) => chosen.push(...files);
export const takeStartFiles = () => chosen.splice(0);
