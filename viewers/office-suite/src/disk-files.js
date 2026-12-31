/**
 * Documents that save back to the file they were opened from. The library copy stays the working
 * copy: Save writes it first and then the file on disk, while everything else that stores a
 * document (closing a tab, live changes, assistant edits, restored versions) writes only the
 * library, and the document bar says that the file on disk is behind.
 *
 * The link is part of the document's record in the profile's locations database (`sources`, beside
 * the connected folders): `{ id, folderId?, folderName?, path?, file }`, where `file` is
 * `{ target, name, stamp, digest }`. `digest` is the SHA-256 of what Office last read from or
 * wrote to the file, so an edit made by another app is noticed and never overwritten.
 *
 * A document has one destination: one that is connected to a cloud service or embedded in another
 * document is never linked.
 */
import { DiskChangedError, isMissing, sameStamp } from './disk-target.js';
import { renameSavedFile } from './name-file.js';

export const extensionOf = (name) => /\.([^.\\/]+)$/u.exec(name)?.[1].toLowerCase() ?? '';
export const canLink = (doc) => !doc.cloud && !doc.parent;

export async function digestOf(bytes) {
	const hash = new Uint8Array(await crypto.subtle.digest('SHA-256', bytes));
	return Array.from(hash, (byte) => byte.toString(16).padStart(2, '0')).join('');
}

/** The file type of the document's bytes, which a macro project can change under the same name. */
async function formatOf(doc) {
	if (doc.bytes[0] !== 0x50 || doc.bytes[1] !== 0x4b) return extensionOf(doc.name);
	const { officePackageExtension } = await import('ooxml-core/opc/vba');
	return (await officePackageExtension(doc.bytes)) ?? extensionOf(doc.name);
}

/** Why the file on disk is not the saved document. First in the label, which a phone cuts short. */
const BEHIND = {
	behind: 'File on disk is behind',
	access: 'File on disk needs your permission',
	conflict: 'File on disk was changed',
	format: 'File on disk needs another type',
	missing: 'File on disk was not found',
	failed: 'File on disk was not written',
};

const localEditsName = (name) => name.replace(/(\.[^.]+)$/u, ' (local edits)$1');

const movedMessage = (name) =>
	`${name} was moved or deleted. Your changes are saved in the library. Use Save as to choose a file.`;

export class DiskFiles {
	/** Links of the documents this window opened: `{ record, checked, current, trouble }`. */
	links = new Map();

	/**
	 * @param {object} deps `store` and `sessions` of the suite; `records` (`get`, `put`, `delete`,
	 * `getAll`) for the locations database; `disk`, the module disk-target.js; `ask`, the dialogs
	 * of disk-dialogs.js; `changed()` after a link or its state changed; `lock(name, work)` to run
	 * `work` in one window at a time.
	 */
	constructor(deps) {
		Object.assign(this, deps);
	}

	/** Reads the document's link again: another window can have written the file or removed it. */
	async track(id) {
		const record = await this.records.get(id);
		const known = this.links.get(id)?.record.file;
		if (
			known &&
			record?.file?.digest === known.digest &&
			(await this.disk.sameTarget(record.file.target, known.target))
		)
			return;
		if (record?.file) this.set(record);
		else if (this.links.delete(id)) this.changed();
	}
	set(record, state = {}) {
		const { trouble, refused, current } = this.links.get(record.id) ?? {};
		this.links.set(record.id, { trouble, refused, current, ...state, record });
		this.changed();
	}
	async refresh() {
		for (const id of this.links.keys()) await this.track(id);
	}
	name(id) {
		return this.links.get(id)?.record.file.name;
	}
	trouble(id) {
		return this.links.get(id)?.trouble;
	}

	/** Where the last saved version is, or undefined for a document without a file on disk. */
	label(doc) {
		const link = this.links.get(doc.id);
		if (!link) return undefined;
		if (link.checked !== doc.revision) void this.check(doc).catch(() => {});
		if (link.current === undefined) return undefined;
		const { name } = link.record.file;
		return link.current
			? `Saved to ${name} on disk`
			: `${BEHIND[link.trouble ?? 'behind']}; ${name} is saved to this device`;
	}
	/** Compares the saved document with what is on disk as Office last saw it. */
	async check(doc) {
		const link = this.links.get(doc.id);
		if (!link) return true;
		link.checked = doc.revision;
		const current = (await digestOf(doc.bytes)) === link.record.file.digest;
		// A later revision, or another link, is checked on its own.
		if (this.links.get(doc.id) !== link || link.checked !== doc.revision) return current;
		const changed = link.current !== current;
		link.current = current;
		if (current) link.trouble = undefined;
		if (changed) this.changed();
		return current;
	}

	async isInLibrary(id) {
		return (await this.store.listInfo()).some((doc) => doc.id === id);
	}
	/** The library document that is linked to this file, if any. */
	async find(target) {
		for (const { id, file } of await this.records.getAll())
			if (file && (await this.disk.sameTarget(file.target, target)) && (await this.isInLibrary(id)))
				return id;
		return undefined;
	}
	/**
	 * Links a document to the file it was read from. `file` is what was read: `{ target, name,
	 * bytes, stamp? }`, and `source` its place in a connected folder. A document that was already
	 * in the library takes over a newer file, unless it has changes of its own: then the user
	 * chooses.
	 */
	async open(doc, file, source) {
		if (!canLink(doc)) return doc;
		const digest = await digestOf(file.bytes);
		const stamp = file.stamp ?? null;
		const known = await this.records.get(doc.id);
		const link = { target: file.target, name: file.name, stamp, digest };
		const record = { ...known, ...source, id: doc.id, file: link };
		const saved = await digestOf(doc.bytes);
		if (saved === digest || known?.file?.digest === digest) {
			await this.records.put(record);
			this.set(record, { checked: doc.revision, current: saved === digest });
			return doc;
		}
		const isAhead = this.sessions.isEdited(doc.id) || saved !== known?.file?.digest;
		if (isAhead && (await this.ask.reopened(file.name)) !== 'disk') {
			// The old link stays, so that Save notices the newer file and asks again.
			const unread = { ...link, stamp: null, digest: '' };
			const kept = { ...record, file: known?.file ?? unread };
			await this.records.put(kept);
			this.set(kept, { current: false, trouble: 'conflict' });
			return doc;
		}
		return this.takeDiskVersion(doc.id, record, file.bytes, known?.file?.digest);
	}
	/**
	 * The document becomes the version on disk. Changes made since the file had the digest `known`
	 * stay in the library as a file of their own.
	 */
	async takeDiskVersion(id, record, bytes, known) {
		const next = await this.sessions.withLocalEdits(id, async (saveLocal) => {
			const doc = (saveLocal && (await saveLocal())) ?? (await this.store.get(id));
			if (![known, record.file.digest].includes(await digestOf(doc.bytes)))
				await this.store.create(localEditsName(doc.name), doc.bytes);
			const version = { ...doc, bytes, revision: doc.revision + 1, modified: Date.now() };
			await this.store.commit(
				[{ document: version, expected: doc.revision }],
				'Opened the version on disk',
			);
			await this.sessions.reload(version);
			return version;
		});
		await this.records.put(record);
		this.set(record, { checked: next.revision, current: true, trouble: undefined });
		return next;
	}

	/**
	 * The Save command. `saveLocal` writes the library; the file on disk follows when the user
	 * allows it. The permission is asked for first, while the click or key press still counts.
	 */
	async save(id, saveLocal, { again = false } = {}) {
		const link = this.links.get(id);
		if (!link) return saveLocal();
		if (again) link.refused = false;
		const { target } = link.record.file;
		const isNeeded = link.current === false || this.sessions.isEdited(id);
		const permission =
			isNeeded && !link.refused
				? this.disk.askToWrite(target)
				: Promise.resolve(this.disk.mayWrite(target)).catch(() => 'prompt');
		const doc = await saveLocal();
		const answer = await permission;
		// One destination at a time: a document that a cloud service took over leaves its file alone.
		if (!canLink(doc)) {
			await this.unlink(id);
			return doc;
		}
		if (answer === 'granted') return this.write(doc);
		if (answer === 'missing') {
			this.fail(id, 'missing');
			throw new Error(movedMessage(link.record.file.name));
		}
		if (isNeeded) link.refused = true;
		await this.check(doc);
		if (!link.current) this.fail(id, 'access');
		return doc;
	}
	fail(id, trouble) {
		const link = this.links.get(id);
		if (!link) return;
		Object.assign(link, { trouble, current: false });
		this.changed();
	}
	/** Writes the saved document to its file. Asks first when the file is not as Office left it. */
	async write(doc) {
		let accepted;
		for (let attempt = 1; ; attempt++) {
			const result = await this.lock(`ooxml-disk-${doc.id}`, () =>
				this.writeOnce(doc, accepted),
			).catch((cause) => {
				// Whatever changed between the comparison and the write is compared again.
				if (cause instanceof DiskChangedError && attempt < 5) return { again: true };
				const { name } = this.links.get(doc.id)?.record.file ?? { name: 'The file' };
				this.fail(doc.id, isMissing(cause) ? 'missing' : 'failed');
				throw new Error(
					isMissing(cause)
						? movedMessage(name)
						: `Office could not write ${name} on disk. Your changes are saved in the library. Close other apps that use the file, then save again.`,
					{ cause },
				);
			});
			if (result.done) return doc;
			if (result.again) continue;
			if (result.format) {
				this.fail(doc.id, 'format');
				const choice = await this.ask.format(this.name(doc.id), result.format);
				return choice === 'save-as' ? this.saveAs(doc.id) : doc;
			}
			const { conflict } = result;
			this.fail(doc.id, 'conflict');
			const choice = await this.ask.changed(this.name(doc.id));
			if (choice === 'both') return this.saveAs(doc.id);
			if (choice === 'disk') {
				const { record } = this.links.get(doc.id);
				const file = { ...record.file, stamp: conflict.stamp, digest: conflict.digest };
				return this.takeDiskVersion(
					doc.id,
					{ ...record, file },
					conflict.bytes,
					record.file.digest,
				);
			}
			if (choice !== 'overwrite') return doc;
			accepted = conflict.digest;
		}
	}
	/** One attempt, in one window at a time. `accepted` is the changed version to replace. */
	async writeOnce(doc, accepted) {
		const record = await this.records.get(doc.id);
		// Another window stopped saving to the file.
		if (!record?.file) {
			await this.track(doc.id);
			return { done: true };
		}
		const { target, name, digest: known, stamp: last } = record.file;
		const digest = await digestOf(doc.bytes);
		let stamp = await this.disk.readStamp(target);
		let seen = known;
		if (!last || !sameStamp(stamp, last)) {
			const onDisk = await this.disk.readTarget(target);
			stamp = onDisk.stamp;
			seen = await digestOf(onDisk.bytes);
			if (seen !== digest && seen !== known && seen !== accepted)
				return { conflict: { ...onDisk, digest: seen } };
		}
		if (seen !== digest) {
			const format = await formatOf(doc);
			if (format !== extensionOf(name)) return { format };
			stamp = await this.disk.writeTarget(target, doc.bytes, stamp);
		}
		const next = { ...record, file: { ...record.file, stamp, digest } };
		await this.records.put(next);
		this.set(next, { checked: doc.revision, current: true, trouble: undefined });
		return { done: true };
	}

	/** Saves the document in a new file, which becomes the one that Save writes. */
	async saveAs(id) {
		const doc = await this.sessions.save(id);
		if (!canLink(doc)) throw new Error('This document is saved with the file it belongs to.');
		const extension = await formatOf(doc);
		const stem = doc.name.replace(/\.[^.]+$/u, '');
		const pick = () => this.disk.pickToSave(`${stem}.${extension}`, extension);
		// Writing a large document can outlast the click that the browser's picker needs.
		const picked = await pick().catch((error) => {
			if (error?.name !== 'SecurityError' && error?.name !== 'NotAllowedError') throw error;
			return this.ask.pick(pick);
		});
		if (!picked) return doc;
		if (extensionOf(picked.name) !== extension)
			throw new Error(`Keep the .${extension} extension. Choose Save as again to pick a file.`);
		let stamp;
		try {
			stamp = await this.disk.writeTarget(picked.target, doc.bytes);
		} catch (cause) {
			throw new Error(
				`Office could not write ${picked.name}. Your changes are saved in the library. Try Save as again.`,
				{ cause },
			);
		}
		const digest = await digestOf(doc.bytes);
		// The file now holds this document, whichever one it was linked to before.
		for (const record of await this.records.getAll())
			if (
				record.id !== id &&
				record.file &&
				(await this.disk.sameTarget(record.file.target, picked.target))
			)
				await this.unlink(record.id);
		const record = { id, file: { ...picked, stamp, digest } };
		await this.records.put(record);
		this.set(record, { checked: doc.revision, current: true, trouble: undefined, refused: false });
		if (picked.name === doc.name) return doc;
		const open = this.sessions.sessions.get(id);
		const rename = () => renameSavedFile(open?.doc ?? doc, picked.name, this.store, this.sessions);
		return open ? this.sessions.queue(open, rename) : rename();
	}

	/** Stops saving to the file, which stays as it is. */
	async unlink(id) {
		const record = await this.records.get(id);
		if (record?.folderId) {
			const { file: _file, ...source } = record;
			await this.records.put(source);
		} else if (record) await this.records.delete(id);
		if (this.links.delete(id)) this.changed();
	}
}
