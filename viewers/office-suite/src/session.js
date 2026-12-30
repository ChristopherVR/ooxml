import { cloudReadOnly } from './cloud-files.js';
import { previewRefusal, reportSuiteError, VersionHistorySaveError } from './errors.js';
import { lockInput, takeComposed, takeQueued } from './session-lock.js';
import { openEditor } from './session-open.js';
import { deepActive, focusPlace, holds, returnFocus } from './focus-place.js';
import { displayLanguage, onSettings } from './settings.js';

/**
 * Why a presentation that stayed open after its load failed is not saved, exported or sent. The
 * error carries its name as `incomplete`: saving again cannot help, closing it can.
 */
const incompleteRefusal = (name) =>
	Object.assign(
		new Error(
			`${name} did not finish loading, so it cannot replace the full file. Use "Save the loaded slides as a copy" in the presentation to keep your edits.`,
		),
		{ incomplete: name },
	);

function requireWritableOriginal(session, bytes) {
	const { editor } = session;
	if (session.incomplete) throw incompleteRefusal(session.doc.name);
	if (session.preview) throw previewRefusal(session.doc.name);
	if (editor.requiresRecoveryCopy?.())
		throw new Error('Download the recovered document separately to keep the original file.');
	if (editor.requiresConversionCopy?.())
		throw new Error('Download the converted file separately to keep the original file.');
	if (editor.requiresSignatureCopy?.())
		throw new Error(
			'Saving would remove digital signatures. Download a separate copy to keep the signed original.',
		);
	if (editor.requiresMacroCopy?.(bytes))
		throw new Error(
			'Some macro content cannot be preserved. Download a separate copy to keep your edits and the original file.',
		);
}

async function savedName(session, bytes) {
	const name = session.doc.name;
	let extension = session.editor.savedExtension?.(bytes);
	// A project already in the file can change the package type without
	// edits in the VBA dialog. Encrypted output uses the editor's answer.
	if (bytes[0] === 0x50 && bytes[1] === 0x4b) {
		const { officePackageExtension } = await import('ooxml-core/opc/vba');
		extension = (await officePackageExtension(bytes)) ?? extension;
	}
	if (!extension || name.toLowerCase().endsWith(`.${extension}`)) return name;
	return `${name.replace(/\.[^./\\]+$/, '')}.${extension}`;
}

/**
 * One live editor per document id. Save operations are serialized per session. A session whose
 * editor shows the assistant's suggestions (`preview`, see {@link SuiteSessions.setPreview}) is
 * never saved, exported, printed or copied out until the review applies, discards or keeps them.
 *
 * A long presentation can be edited (`editor` set, `loading` over) before `ready` resolves, which
 * waits for all of it: whatever reads or replaces the document awaits `ready` first. When that load
 * fails after an edit the session stays, `incomplete`, and its slides never reach the library, a
 * cloud file or the assistant; opening the file again reads the stored bytes.
 */
export class SuiteSessions {
	constructor(store, host, update, command) {
		Object.assign(this, { store, host, update, command });
		this.sessions = new Map();
		// The editors show the display language, whatever the workspace around them is written in.
		onSettings((_settings, keys) => {
			if (!keys.includes('locale')) return;
			for (const { node } of this.sessions.values()) Object.assign(node, displayLanguage());
		});
	}
	async open(doc) {
		if (this.sessions.has(doc.id)) return this.sessions.get(doc.id).ready;
		const node = document.createElement('section');
		node.className = 'document-host';
		node.setAttribute('aria-label', doc.name);
		Object.assign(node, displayLanguage());
		const loader = document.createElement('div');
		loader.className = 'document-loading';
		loader.setAttribute('role', 'status');
		loader.textContent = `Opening ${doc.name}…`;
		node.append(loader);
		this.host.append(node);
		const session = { doc, node, version: 0, saved: 0, loading: true, pending: Promise.resolve() };
		this.sessions.set(doc.id, session);
		const recovery = this.store.recovery(doc.id, () => session.doc.revision);
		const live = this.remote?.liveStorage?.(this, session);
		const mount = async (editable) => {
			const { mountEditor } = await import('./editors.js');
			return mountEditor(
				node,
				doc,
				() => {
					if (!session.loading) {
						const wasClean = session.version === session.saved;
						session.version++;
						if (wasClean) this.update();
						// Undo and redo change what the bar shows without moving to another slide or page.
						else this.moved?.();
					}
				},
				// An embedded file that the document can store again opens over it (object-editor.js).
				(command, detail) =>
					detail?.update
						? import('./object-editor.js')
								.then((editor) =>
									editor.openObjectIn(this, session, detail, mountEditor, focusPlace, returnFocus),
								)
								.catch(reportSuiteError)
						: this.command(command, doc.id, detail),
				// The slide or page in view, or the selection's formatting, changed (Simple view's bar).
				() => {
					if (!session.loading) this.moved?.();
				},
				{
					readRecovery: async (key) => (session.preview ? undefined : recovery.readRecovery(key)),
					writeRecovery: async (entry) => {
						if (!session.preview) await recovery.writeRecovery(entry);
					},
					clearRecovery: async (key) => {
						if (!session.preview) await recovery.clearRecovery(key);
					},
					...(recovery.replaceRecovery && {
						replaceRecovery: async (key, expected, next) =>
							!session.preview && recovery.replaceRecovery(key, expected, next),
					}),
					...(await live),
				},
				editable,
			);
		};
		session.ready = openEditor(session, {
			mount,
			readOnly: () => this.readOnly(doc),
			shown: (early) => {
				loader.remove();
				if (early) this.update();
			},
			discard: () => this.discard(session),
		});
		return session.ready;
	}
	async save(id, { cloud = true } = {}) {
		const s = await this.sessions.get(id)?.ready;
		if (!s) return this.store.get(id);
		// The assistant's suggestions on screen are a preview: only their review panel saves them.
		if (s.preview) throw previewRefusal(s.doc.name);
		const run = async () => {
			if (s.preview) throw previewRefusal(s.doc.name);
			if (s.incomplete) throw incompleteRefusal(s.doc.name);
			// Edits of an embedded file that is open belong to the document being saved.
			await s.object?.store();
			await s.editor.flush?.();
			await s.settle?.();
			const version = s.version;
			const source = s.doc;
			// A queued save can outlive its tab, an assistant review or a reload.
			const requireCurrent = () => {
				if (s.preview) throw previewRefusal(s.doc.name);
				if (s.loading || this.sessions.get(id) !== s || s.doc !== source || s.version !== version)
					throw new Error('The document changed during save. Please save again.');
			};
			requireCurrent();
			if (version === s.saved) {
				const latest = await this.store.get(id).catch((cause) => {
					// A canceled database read here is not a canceled user action.
					if (!(cause instanceof DOMException)) throw cause;
					throw new Error(
						'Office could not check the saved version on this device. Your document is still open. Try the action again.',
						{ cause },
					);
				});
				requireCurrent();
				if (latest.revision !== source.revision) {
					const unlock = this.lock([id]);
					try {
						await this.reload(latest);
					} finally {
						unlock();
					}
				}
				return cloud ? this.saveRemote(latest) : latest;
			}
			if (await this.readOnly(s.doc))
				throw new Error(
					'This connected document is read-only. Download a copy to edit separately.',
				);
			requireCurrent();
			requireWritableOriginal(s);
			const bytes = await s.editor.save();
			requireCurrent();
			requireWritableOriginal(s, bytes);
			const changes = [];
			let next = {
				...s.doc,
				name: await savedName(s, bytes),
				bytes,
				revision: s.doc.revision + 1,
				modified: Date.now(),
				...(s.doc.cloud ? { cloud: { ...s.doc.cloud, pending: true } } : {}),
			};
			const child = next;
			while (next.parent) {
				const p = next.parent;
				// A parent that still loads could be edited, or need its original, by the time it is written.
				await this.sessions.get(p.id)?.ready.catch(() => {});
				const parent = await this.store.get(p.id);
				if (this.isEdited(p.id))
					throw new Error('Save the parent document before saving its embedded document.');
				if (parent.revision !== p.revision)
					throw new Error('The parent changed. Reopen the embedded document before saving.');
				const { replaceEmbeddedPackage } = await import('ooxml-core/opc');
				const bytes = await replaceEmbeddedPackage(parent.bytes, p.path, next.bytes);
				if (parent.kind === 'vsdx') {
					const { assertVisioPackageFits } = await import('ooxml-core/visio');
					await assertVisioPackageFits(bytes);
				}
				next.parent = { ...p, revision: parent.revision + 1 };
				changes.push({ document: next, expected: next.revision - 1 });
				next = {
					...parent,
					bytes,
					revision: parent.revision + 1,
					modified: Date.now(),
					...(parent.cloud ? { cloud: { ...parent.cloud, pending: true } } : {}),
				};
			}
			changes.push({ document: next, expected: next.revision - 1 });
			requireCurrent();
			if (changes.some((c) => c.document.id !== id && this.isEdited(c.document.id)))
				throw new Error('A document changed while saving. Please try again.');
			for (const { document } of changes) {
				const open = this.sessions.get(document.id);
				if (open) requireWritableOriginal(open, document.bytes);
			}
			const unlock = this.lock(changes.map((c) => c.document.id));
			try {
				try {
					await this.store.commit(changes);
				} catch (error) {
					if (error instanceof VersionHistorySaveError) throw error;
					if (/changed in another session/u.test(error?.message))
						throw new Error(
							'This file changed in another tab. Your edits are still open. Download a copy before reopening it.',
							{ cause: error },
						);
					throw new Error(
						'Could not save the file. Your edits are still open. Try saving again or download a copy.',
						{ cause: error },
					);
				}
				s.doc = child;
				s.saved = version;
				s.node.setAttribute('aria-label', child.name);
				if (s.version === version) s.editor.clean?.(child.name, bytes);
				for (const change of changes)
					if (change.document.id !== id) await this.reload(change.document);
			} finally {
				unlock();
			}
			this.update();
			if (cloud) await this.saveRemote(next);
			return this.store.get(child.id);
		};
		const result = s.pending.then(run);
		s.pending = result.catch(() => {});
		return result;
	}
	/**
	 * Marks `session` as showing the assistant's suggestions (ai/review.js) or not. While it does,
	 * the suite refuses to save or download it and its editor offers no command that takes the
	 * document out of the suite (Save As, Export, Print, Share, Copy).
	 */
	setPreview(session, on) {
		session.preview = on;
		session.editor.hold?.(on);
		session.node.toggleAttribute('data-preview', on);
	}
	/**
	 * The document as a request to the assistant reads it: the user's own edits are saved first,
	 * while a document showing the assistant's suggestions is read as last saved and its
	 * suggestions stay unsaved.
	 */
	async forContext(id) {
		const s = await this.sessions.get(id)?.ready;
		return s?.preview ? this.store.get(id) : this.save(id, { cloud: false });
	}
	/** Rename only changes the saved name. Opening the dialog must never flush or save edits. */
	async forRename(id) {
		const s = await this.sessions.get(id)?.ready;
		if (!s) return this.store.get(id);
		await s.pending;
		if (s.preview) throw previewRefusal(s.doc.name);
		if (s.incomplete) throw incompleteRefusal(s.doc.name);
		return s.doc;
	}
	isDirty(id) {
		return this.isEdited(id) || Boolean(this.sessions.get(id)?.doc.cloud?.pending);
	}
	/** Reopening a cloud file can replace a live editor. Flush pending input
	 * before asking about it and hold the editor through copying and reload. */
	async withLocalEdits(id, replace) {
		const session = await this.sessions.get(id)?.ready;
		if (!session) return replace();
		const unlock = this.lock([id]);
		try {
			await session.pending;
			if (session.preview) throw previewRefusal(session.doc.name);
			await session.editor.flush?.();
			if (session.loading || this.sessions.get(id) !== session)
				throw new Error('The open document changed. Please open the cloud file again.');
			return await replace(async () => {
				const local = await this.save(id, { cloud: false });
				if (session.preview || this.sessions.get(id) !== session || this.isEdited(id))
					throw new Error('The document changed while preparing a local copy. Please try again.');
				return local;
			});
		} finally {
			unlock();
		}
	}
	/** Export works even when a stale local revision or cloud conflict prevents saving. */
	async export(id) {
		const session = await this.sessions.get(id)?.ready;
		if (!session) {
			// A local read can abort without a user cancelling a picker.
			try {
				return await this.store.get(id);
			} catch (cause) {
				throw new Error('Office could not read the saved file. Try downloading it again.', {
					cause,
				});
			}
		}
		if (session.preview) throw previewRefusal(session.doc.name);
		if (session.incomplete) throw incompleteRefusal(session.doc.name);
		const unlock = this.lock([id]);
		try {
			await session.object?.store();
			await session.editor.flush?.();
			const bytes = await session.editor.save({ copy: true });
			const copyOnly =
				session.editor.requiresMacroCopy?.(bytes) ||
				session.editor.requiresSignatureCopy?.() ||
				session.editor.requiresRecoveryCopy?.() ||
				session.editor.requiresConversionCopy?.();
			let name = await savedName(session, bytes);
			if (copyOnly && name.toLowerCase() === session.doc.name.toLowerCase())
				name = name.replace(/(\.[^./\\]+)$/, '-copy$1');
			return { ...session.doc, name, bytes };
		} catch (cause) {
			// This command prepares a download, not a picker that the user can cancel.
			if (cause?.name !== 'AbortError') throw cause;
			throw new Error('Office could not prepare a copy to download. Try downloading it again.', {
				cause,
			});
		} finally {
			unlock();
		}
	}
	/** Runs `work` on an open document after the saves before it, and before those after it. */
	queue(session, work) {
		const result = session.pending.then(work);
		session.pending = result.catch(() => {});
		return result;
	}
	/** The name for bytes the editor wrote; throws when only a copy of the file may be saved. */
	nameToSave(session, bytes) {
		requireWritableOriginal(session, bytes);
		return savedName(session, bytes);
	}
	/** Live changes of a document moved on (see cloud-live.js). */
	liveChanged(session, status, label, isClean) {
		session.liveLabel = label;
		// The editor has nothing that is not stored; any edit since would have made it `pending`.
		if (isClean && status.state === 'live') session.saved = session.version;
		this.update();
	}
	/** What the user edits in this tab: the embedded file open over the document, else that. */
	shown(id) {
		let shown = this.sessions.get(id);
		while (shown?.object) shown = shown.object;
		return shown;
	}
	isEdited(id) {
		const s = this.sessions.get(id);
		return Boolean(s && (s.incomplete || s.version !== s.saved || s.object?.edited()));
	}
	async readOnly(doc) {
		const seen = new Set();
		while (doc) {
			if (cloudReadOnly(doc)) return true;
			if (!doc.parent || seen.has(doc.id)) return false;
			seen.add(doc.id);
			doc = await this.store.get(doc.parent.id);
		}
		return false;
	}
	async saveRemote(doc) {
		if (!doc.cloud?.pending) return doc;
		if (!this.remote)
			throw new Error('Cloud storage is not configured. Changes are kept on this device.');
		const unlock = this.lock([doc.id]);
		try {
			const session = this.sessions.get(doc.id);
			const next = await this.remote.save(doc, session?.connection?.());
			if (session) session.doc = next;
			this.update();
			return next;
		} finally {
			unlock();
		}
	}
	/**
	 * Refuse input to these documents until the returned function runs; focus stays put. A save
	 * asked for meanwhile runs once the last lock on its document is released.
	 */
	lock(ids) {
		const locked = ids.map((id) => this.sessions.get(id)).filter(Boolean);
		const unlocks = locked.map((s) => lockInput(s.node));
		return () =>
			locked.forEach((s, index) => {
				if (!unlocks[index]()) return;
				this.settleComposed(s);
				// The suite's command callback reports a failure itself.
				for (const command of takeQueued(s.node))
					void this.command(command, s.doc.id).catch(() => {});
			});
	}
	/**
	 * Accounts for what an input method wrote while the document was locked. Text a reload threw
	 * away is typed again where the caret is; text still in the editor is an unsaved edit, so the
	 * tab shows it and the next save keeps it.
	 */
	settleComposed(s) {
		const lost = s.lostComposition;
		s.lostComposition = '';
		if (lost) {
			if (!holds(s.node, deepActive())) s.editor.focus?.();
			if (holds(s.node, deepActive())) document.execCommand('insertText', false, lost);
		}
		if (takeComposed(s.node)) {
			s.version++;
			this.update();
		}
	}
	async reload(doc) {
		const s = this.sessions.get(doc.id);
		if (!s) return;
		// Preview documents need not have been committed; derive their cloud state from the bytes.
		if (doc.cloud)
			doc = {
				...doc,
				cloud: {
					...doc.cloud,
					pending: bytesDiffer(doc.bytes, doc.cloud.baseline),
				},
			};
		// No edit may land in slides that are about to be replaced, or in the first ones of the new
		// document while the rest of it loads.
		const unlock = this.lock([doc.id]);
		try {
			await s.ready;
			// The user stays on the same cells, caret, slide or page, and keeps keyboard focus.
			const place = focusPlace(s.node);
			// An embedded file with edits stays open to save a copy: it has no place in the new content.
			if (!s.object?.edited()) s.object?.dispose();
			const back = s.editor.keep?.();
			s.loading = true;
			// What was asked for with the content of before is refused (cloud-live.js).
			s.loads = (s.loads ?? 0) + 1;
			await s.editor.load(doc.bytes);
			back?.(Boolean(place));
			if (place && !returnFocus(s.node, place)) s.editor.focus?.();
			// The new content lacks what an input method wrote during the lock: type it again.
			s.lostComposition = (s.lostComposition ?? '') + takeComposed(s.node);
			s.doc = doc;
			s.version = 0;
			s.saved = 0;
			s.incomplete = false;
			s.cloudReadOnly = await this.readOnly(doc);
			s.editor.setCloudReadOnly?.(s.cloudReadOnly);
		} finally {
			s.loading = false;
			unlock();
		}
	}
	/** Moves a tab to `index` among the open documents; tab order is the map's order. */
	move(id, index) {
		const s = this.sessions.get(id);
		if (!s) return;
		const order = [...this.sessions.keys()].filter((key) => key !== id);
		order.splice(Math.max(0, Math.min(index, order.length)), 0, id);
		this.sessions = new Map(order.map((key) => [key, key === id ? s : this.sessions.get(key)]));
		this.update();
	}
	close(id) {
		const s = this.sessions.get(id);
		if (!s) return;
		s.closed = true;
		this.discard(s);
	}
	/** Safe to call again: an editor that was still loading when its tab closed arrives later. */
	discard(session) {
		session.object?.dispose();
		if (session.editor && !session.disposed) {
			session.disposed = true;
			session.editor.dispose();
		}
		session.node.remove();
		if (this.sessions.get(session.doc.id) === session) this.sessions.delete(session.doc.id);
	}
}

function bytesDiffer(a, b) {
	if (a === b) return false;
	const len = a.length;
	if (len !== b.length) return true;
	let i = 0;
	if ((a.byteOffset & 3) === 0 && (b.byteOffset & 3) === 0 && len >= 4) {
		const words = len >>> 2;
		const ua = new Uint32Array(a.buffer, a.byteOffset, words);
		const ub = new Uint32Array(b.buffer, b.byteOffset, words);
		for (let w = 0; w < words; w++) {
			if (ua[w] !== ub[w]) return true;
		}
		i = words << 2;
	}
	for (; i < len; i++) {
		if (a[i] !== b[i]) return true;
	}
	return false;
}
