/** One cloud connection for every Office format. Authentication stays with the embedding host. */
export function cloudIdentity(file) {
	return Object.fromEntries(
		['driveId', 'itemId', 'parentId', 'name', 'eTag', 'cTag', 'kind', 'access']
			.filter((key) => file[key] !== undefined)
			.map((key) => [key, file[key]]),
	);
}

/**
 * A connected file shows the service's name until it is renamed in the workspace. That name stays
 * through later saves and downloads of the same file; a copy in the cloud brings its own.
 */
export function cloudDocumentName(doc, file, keyOf) {
	const known = doc?.cloud?.file;
	return known?.name && doc.name !== known.name && keyOf(known) === keyOf(file)
		? doc.name
		: file.name;
}

export const cloudReadOnly = (doc) => Boolean(doc.cloud && doc.cloud.file.access !== 'write');
export const cloudProviderLabel = (doc) => doc?.cloud?.providerLabel ?? 'OneDrive';
export const cloudSaveLabel = (doc, edited = false, live = '') =>
	doc?.cloud && live
		? live
		: edited
			? 'Unsaved changes'
			: doc?.cloud?.pending
				? `Saved on this device; ${cloudProviderLabel(doc)} save pending`
				: doc?.cloud
					? `Saved to ${cloudProviderLabel(doc)}`
					: 'Saved to this device';

export class SuiteCloudStorage {
	/** What each save goes through, by its `cloud.file`: a save without an answer is remembered. */
	connections = new WeakMap();
	constructor(options) {
		Object.assign(
			this,
			{
				id: 'onedrive',
				label: 'OneDrive',
				serializeFile: cloudIdentity,
				keyOf: (file) => JSON.stringify([file.driveId, file.itemId]),
			},
			options,
		);
	}
	configured() {
		return Boolean(this.client);
	}
	connection(doc, options = {}) {
		this.checkProvider(doc);
		if (!this.client)
			throw this.error('OneDrive sign-in is not configured. Your local copy is kept.');
		return this.createSession(
			this.client,
			{ file: doc.cloud.file, bytes: doc.cloud.baseline },
			{ ...this.sessionOptions, merge: this.merge, ...options },
		);
	}
	/** The library document already connected to this cloud file, without reading every document. */
	async find(file) {
		const key = this.keyOf(file);
		// listCloud() is a bytes-free index; stores without it fall back to loading every document.
		const records = this.store.listCloud ? await this.store.listCloud() : await this.store.list();
		const match = records.find(
			(doc) =>
				doc.cloud &&
				(doc.cloud.providerId ?? 'onedrive') === this.id &&
				this.keyOf(doc.cloud.file) === key,
		);
		return match ? this.store.get(match.id) : undefined;
	}
	/**
	 * `transfer` is `{ signal, onProgress }`. Aborting ends the download, and nothing is added to the
	 * library. Once the file has arrived the open completes: the user may be answering a question
	 * about it by then.
	 */
	async open(link, transfer) {
		if (!this.client) throw this.error('OneDrive sign-in is not configured by this host.');
		let opened;
		try {
			opened = await this.client.open(link, transfer);
		} finally {
			// However the provider answers an aborted download, it is no failure to report.
			transfer?.signal?.throwIfAborted();
		}
		return this.adopt(opened);
	}
	/** Adds an opened cloud file ({ file, bytes }) to the library, or reuses its existing document. */
	async adopt(opened) {
		const existing = await this.find(opened.file);
		if (!existing || !this.withLocalEdits) return this.adoptOpened(opened, existing);
		return this.withLocalEdits(existing.id, async (saveLocal) => {
			const current = await this.store.get(existing.id);
			if (
				!current.cloud ||
				current.revision !== existing.revision ||
				this.keyOf(current.cloud.file) !== this.keyOf(opened.file) ||
				current.cloud.file.eTag !== existing.cloud.file.eTag
			)
				throw this.error('The local file changed while opening OneDrive. Please try again.');
			return this.adoptOpened(opened, current, saveLocal);
		});
	}
	async adoptOpened(opened, existing, saveLocal) {
		if (existing && existing.kind !== opened.file.kind)
			throw this.error('The OneDrive file changed format. Your local document is still available.');
		// Edits on this device that OneDrive does not have yet are never replaced silently.
		if (existing && (existing.cloud.pending || this.dirty?.(existing.id))) {
			const unchanged = existing.cloud.file?.eTag === opened.file.eTag;
			const choice = unchanged
				? 'keep'
				: ((await this.stale?.({ doc: existing, remote: opened })) ?? 'keep');
			if (choice === 'keep') {
				this.notice?.(
					unchanged
						? `Reopened your edits from this device. Save to update ${this.label}.`
						: `Kept your edits from this device. ${this.label} has a newer version; Save combines them where possible.`,
				);
				return existing;
			}
			// Open the newer cloud version, keeping the local edits as a separate library file.
			if (saveLocal) existing = await saveLocal();
			if (!existing.cloud || this.keyOf(existing.cloud.file) !== this.keyOf(opened.file))
				throw this.error('The connected file changed. Your edits are still on this device.');
			await this.store.create(
				existing.name.replace(/(\.[^.]+)$/u, ' (local edits)$1'),
				existing.bytes,
			);
		}
		if (existing) return this.stored(existing, opened, true);
		const { name, bytes, cloud } = this.record(opened);
		return this.store.create(name, bytes, { cloud });
	}
	record({ file, bytes }) {
		return {
			name: file.name,
			bytes,
			cloud: {
				providerId: this.id,
				providerLabel: this.label,
				file: this.serializeFile(file),
				// The store commits a structured clone, so baseline and bytes may share one download.
				baseline: bytes,
				pending: false,
			},
		};
	}
	/** Cloud acknowledgement changes metadata, not package content or embedding revisions. */
	async stored(doc, opened, isNew) {
		const next = {
			...doc,
			...this.record(opened),
			name: cloudDocumentName(doc, opened.file, this.keyOf),
			revision: doc.revision + (isNew ? 1 : 0),
			modified: Date.now(),
		};
		await this.store.commit([{ document: next, expected: doc.revision }]);
		if (isNew) await this.adopted?.(next);
		return next;
	}
	async persist(doc, opened, reload = false) {
		const latest = await this.store.get(doc.id);
		if (latest.revision !== doc.revision)
			throw this.error('The local document changed while saving. Your local copy is kept.');
		const next = await this.stored(doc, opened, reload);
		this.changed?.(next);
		return next;
	}
	/** `connection`: that of the open document, when it has one. */
	async save(doc, connection) {
		if (!doc.cloud?.pending) return doc;
		try {
			return await this.upload(doc, connection);
		} finally {
			this.progress?.(doc, null);
		}
	}
	async upload(doc, connection, choices, previous) {
		// The versioned provider writes by item ID and cannot rename the
		// original to match a new package type during an in-place update.
		const original = doc.cloud.file.name;
		if (
			original &&
			original.split('.').pop().toLowerCase() !== doc.name.split('.').pop().toLowerCase()
		)
			throw this.error(
				'The file format changed. Your edits are saved on this device. Download a separate copy to keep the original cloud file intact.',
			);
		const { file } = doc.cloud;
		connection ??= this.connections.get(file) ?? this.connection(doc);
		this.connections.set(file, connection);
		// Each step of the upload (and of a merge) for the host's status; null when it ends.
		const onSaveProgress = (step) => this.progress?.(doc, step);
		try {
			const file = await connection.save(doc.bytes, {
				onSaveProgress,
				...(choices ? { choices } : {}),
			});
			const bytes = connection.getSnapshot?.().baseBytes ?? doc.bytes;
			const combined =
				bytes.length !== doc.bytes.length || bytes.some((value, i) => value !== doc.bytes[i]);
			return await this.persist(doc, { file, bytes }, combined);
		} catch (error) {
			if (!error?.conflict) {
				const messages = {
					authentication:
						'Sign in to Microsoft again. Your edits are saved on this device and remain pending.',
					'access-denied':
						'OneDrive no longer allows this save. Your edits are saved on this device; download a copy or ask the owner for access.',
					locked:
						'This OneDrive file is locked by another editor. Your edits are saved on this device. Try saving again after it is unlocked.',
					'too-large':
						'This file exceeds the OneDrive connection size limit. Your edited copy is kept on this device.',
				};
				// oxlint-disable-next-line eslint/preserve-caught-error -- Provider failures may expose credentials.
				throw this.error(
					messages[error?.code] ??
						'OneDrive save failed. Your changes are saved on this device; check the connection and try again.',
				);
			}
			const action = await this.conflict?.({ doc, conflict: error.conflict, choices, previous });
			// A version for each overlap: merge again, against what the provider has by now.
			// Earlier choices stay: a merge in two steps asks for those of one step at a time.
			if (action?.choices)
				return this.upload(doc, connection, { ...choices, ...action.choices }, error.conflict);
			if (action === 'copy')
				return this.persist(doc, await this.connection(doc).saveCopy(doc.bytes));
			if (action === 'latest') {
				if (error.conflict.remote.file.kind !== doc.kind)
					// oxlint-disable-next-line eslint/preserve-caught-error -- Conflict causes include private document bytes.
					throw this.error(
						'The OneDrive file changed format. Save a separate copy of your edits before reopening it.',
					);
				// Keep an independent library copy before replacing the working document.
				await this.store.create(doc.name.replace(/(\.[^.]+)$/u, ' (local edits)$1'), doc.bytes);
				return this.persist(doc, await this.connection(doc).reload(), true);
			}
			// oxlint-disable-next-line eslint/preserve-caught-error -- Conflict details remain in the recovery flow.
			throw this.error(
				'OneDrive has a newer version. Your edits are kept on this device and remain pending.',
			);
		}
	}
	async share(doc, options) {
		this.checkProvider(doc);
		if (!doc.cloud) throw this.error('This document is not connected to OneDrive.');
		if (!this.client) throw this.error('OneDrive sign-in is not configured.');
		if (options.type === 'existing') {
			// Only the link is needed: ask for the item's metadata, not its whole content.
			const current = this.client.metadata
				? await this.client.metadata(doc.cloud.file)
				: (await this.client.read(doc.cloud.file)).file;
			if (!current.webUrl) throw this.error('The existing OneDrive link is unavailable.');
			return current.webUrl;
		}
		if (!this.client.share)
			throw this.error(`${this.label} does not support creating share links.`);
		return this.client.share(doc.cloud.file, options);
	}
	error(text) {
		return new Error(
			text
				.replaceAll('OneDrive', () => this.label)
				.replaceAll('Microsoft', () => (this.label === 'OneDrive' ? 'Microsoft' : this.label)),
		);
	}
	checkProvider(doc) {
		if (doc.cloud && (doc.cloud.providerId ?? 'onedrive') !== this.id)
			throw this.error(
				'Connect the storage provider that owns this document. Your local copy is kept.',
			);
	}
}

/** Compatibility name for existing suite hosts. */
export { SuiteCloudStorage as SuiteOneDrive };
