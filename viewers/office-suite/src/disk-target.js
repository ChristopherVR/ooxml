/**
 * Reading and writing one file on disk. A target is `{ type: 'browser', handle }` or, in the
 * desktop app, `{ type: 'native', path }`: a path its own dialogs returned, which the Rust side
 * checks again on every call (desktop/src-tauri/src/disk_file.rs).
 *
 * Every write replaces the whole file at once. The browser writes a swap file that takes the
 * file's place when it closes; the desktop app writes a temporary file beside it and renames that.
 */
import { rememberTarget } from './local-files.js';
import { readLocalBytes } from './read-local-bytes.js';

const LIMIT = 32 * 1024 * 1024;

/** The file on disk is not the one the caller compared. Nothing was written. */
export class DiskChangedError extends Error {
	name = 'DiskChangedError';
}
export const isMissing = (error) => error?.name === 'NotFoundError';
export const sameStamp = (a, b) => a?.size === b?.size && a?.modified === b?.modified;

/** The desktop app rejects with one of these words, or a system message. */
async function native(command, args, options) {
	const { invoke } = await import('@tauri-apps/api/core');
	try {
		return await invoke(command, args, options);
	} catch (cause) {
		if (cause === 'changed') throw new DiskChangedError('The file changed on disk.', { cause });
		const error = new Error('The desktop app could not use this file.', { cause });
		if (cause === 'missing') error.name = 'NotFoundError';
		if (cause === 'denied') error.name = 'NotAllowedError';
		throw error;
	}
}

const stampOfFile = (file) => ({ size: file.size, modified: file.lastModified });

/** `{ size, modified }` of the file as it is now. */
export async function readStamp(target) {
	return target.type === 'native'
		? native('disk_file_stat', { path: target.path })
		: stampOfFile(await target.handle.getFile());
}

/** The file's bytes with the stamp they belong to. */
export async function readTarget(target) {
	if (target.type === 'browser') {
		const file = await target.handle.getFile();
		if (file.size > LIMIT) throw new Error('Choose a file smaller than 32 MB.');
		// A file that changes after getFile() no longer reads, so these belong together.
		return { bytes: await readLocalBytes(file), stamp: stampOfFile(file) };
	}
	const stamp = await readStamp(target);
	const bytes = new Uint8Array(await native('disk_file_read', { path: target.path }));
	if (!sameStamp(stamp, await readStamp(target)))
		throw new DiskChangedError('The file changed while it was read.');
	return { bytes, stamp };
}

/**
 * Replaces the file's content and returns its new stamp. With `expected`, the file must still have
 * that stamp just before it is replaced.
 */
export async function writeTarget(target, bytes, expected) {
	let written;
	if (target.type === 'native')
		written = await native('disk_file_write', bytes, {
			headers: {
				'x-disk-path': encodeURIComponent(target.path),
				...(expected && {
					'x-disk-size': String(expected.size),
					'x-disk-modified': String(expected.modified),
				}),
			},
		});
	else {
		const stream = await target.handle.createWritable();
		try {
			await stream.write(bytes);
			if (expected && !sameStamp(expected, await readStamp(target)))
				throw new DiskChangedError('The file changed on disk.');
			await stream.close();
		} catch (error) {
			await stream.abort().catch(() => {});
			throw error;
		}
		written = await readStamp(target);
	}
	if (written.size !== bytes.length)
		throw new Error('The file on disk does not have the size that was written.');
	return written;
}

/** Whether Office may write the file now, without asking. */
export async function mayWrite(target) {
	if (target.type === 'native')
		return (await native('disk_file_allowed', { path: target.path })) ? 'granted' : 'prompt';
	return target.handle.queryPermission({ mode: 'readwrite' });
}

/**
 * Asks the user for permission to write the file, in the browser's own prompt or a system dialog.
 * The browser shows its prompt only for a recent click or key press; without one the answer stays
 * `prompt`. A file that is gone on the desktop answers `missing`.
 */
export async function askToWrite(target) {
	try {
		if ((await mayWrite(target)) === 'granted') return 'granted';
		if (target.type === 'native')
			return (await native('disk_file_allow', { path: target.path })) ? 'granted' : 'denied';
		return await target.handle.requestPermission({ mode: 'readwrite' });
	} catch (error) {
		return target.type === 'native' && isMissing(error) ? 'missing' : 'prompt';
	}
}

export async function sameTarget(a, b) {
	if (!a || !b || a.type !== b.type) return false;
	return a.type === 'native' ? a.path === b.path : a.handle.isSameEntry(b.handle);
}

/** `{ target, name }` of a new or replaced file, or undefined when the user cancels. */
export async function pickToSave(suggestedName, extension) {
	if (globalThis.window?.__TAURI_INTERNALS__) {
		const picked = await native('disk_file_save_as', { name: suggestedName, extension });
		return picked
			? { target: { type: 'native', path: picked.path }, name: picked.name }
			: undefined;
	}
	try {
		const handle = await window.showSaveFilePicker({
			suggestedName,
			excludeAcceptAllOption: true,
			types: [
				{
					description: `.${extension} file`,
					accept: { 'application/octet-stream': [`.${extension}`] },
				},
			],
		});
		return { target: { type: 'browser', handle }, name: handle.name };
	} catch (error) {
		if (error?.name === 'AbortError') return undefined;
		throw error;
	}
}

/** The desktop app's Open dialog. Each file is read once here and keeps its path. */
export async function pickNativeFiles() {
	const files = [];
	for (const { name, path } of await native('disk_file_open', {})) {
		const target = { type: 'native', path };
		try {
			const { bytes, stamp } = await readTarget(target);
			const file = new File([bytes], name, { lastModified: stamp.modified });
			rememberTarget(file, target);
			files.push(file);
		} catch (cause) {
			throw new Error(
				'Could not read a selected file. Choose files up to 32 MB that no other app has locked.',
				{ cause },
			);
		}
	}
	return files;
}
