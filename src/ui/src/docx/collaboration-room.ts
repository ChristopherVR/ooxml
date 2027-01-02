// The declarative `collaboration` property of `<docx-editor>`: loads the collaboration stack if it
// is not loaded yet, opens (or borrows) a room session, waits for it to be usable, then binds the
// loaded document through the Yjs mode that `startYjsCollaboration` exposes. Also reports the
// state of any Yjs binding, however started.
import {
	collaborationStateOf,
	isUpdateRefusal,
	onCollaborationStateChange,
	sanitizeUserName,
	type CollabSession,
} from 'ooxml-core/collab/light';
import {
	docxCollaborationReady,
	docxCollaborationStack,
	prepareDocxCollaboration,
} from './collaboration-loader';
import { docToModel, modelToDoc } from './model-adapter';
import { schema } from './schema';
import type { WordYjsOptions } from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import type { EditorState } from 'prosemirror-state';
import type { EditorCore } from './editor-core';
import { renderDocument } from './editor-render';
import { emit } from './events';
import { dispatchDocumentError } from './editor-host';
import {
	OFF_STATE,
	type DocxCollaborationOptions,
	type DocxCollaborationState,
} from './collaboration-types';

/** What the controller needs from the editor. */
export interface RoomHost {
	/** The editor is mounted with a view the document can be bound to. */
	ready(): boolean;
	/** A document is being loaded; joining waits for it. */
	loading(): boolean;
	author(): string;
	join(session: CollabSession, options: WordYjsOptions): void;
	leave(): void;
	error(error: Error): void;
	changed(state: DocxCollaborationState): void;
}

interface Opened {
	session: CollabSession;
	owned: boolean;
}

export class DocxRoom {
	#wanted: DocxCollaborationOptions | undefined;
	/** Bumped by every leave, so a join still waiting for its session is abandoned. */
	#epoch = 0;
	#pending: Opened | undefined;
	#mine: Opened | undefined;
	#cancelWait: (() => void) | undefined;
	#watching: { session: CollabSession; stop: () => void } | undefined;
	/** The collaboration stack is downloading for a join. */
	#preparing = false;

	constructor(private readonly host: RoomHost) {}

	/** The options of the declarative `collaboration` property, if set. */
	get wanted(): DocxCollaborationOptions | undefined {
		return this.#wanted;
	}

	/** Joined or joining through the property. */
	get busy(): boolean {
		return this.#pending !== undefined || this.#mine !== undefined;
	}

	/** The session of a join still waiting to bind, for `reconnectCollaboration`. */
	get pendingSession(): CollabSession | undefined {
		return this.#pending?.session;
	}

	/** Declarative sharing: while set, the open document is shared; undefined leaves. */
	want(options: DocxCollaborationOptions | undefined): void {
		if (options === this.#wanted) return;
		this.#wanted = options;
		this.leave();
		this.resume();
	}

	/** Forgets the property and leaves. True when there was anything to leave. */
	stop(): boolean {
		const had = this.busy || this.#wanted !== undefined;
		this.#wanted = undefined;
		this.leave();
		return had;
	}

	/** Leaves before the document is replaced; true when it was shared through the property. */
	suspend(): boolean {
		const was = this.busy;
		this.leave();
		return was;
	}

	/** Joins the wanted room with the document now open. */
	resume(): void {
		const wanted = this.#wanted;
		if (!wanted || this.busy || !this.host.ready() || this.host.loading()) return;
		if (!docxCollaborationReady()) {
			// Joins once the stack is here, if the room is still wanted then (resume checks again).
			if (this.#preparing) return;
			this.#preparing = true;
			prepareDocxCollaboration().then(
				() => {
					this.#preparing = false;
					this.resume();
				},
				(cause: unknown) => {
					this.#preparing = false;
					if (this.#wanted) this.host.error(asError(cause));
				},
			);
			return;
		}
		this.#join(wanted).catch((cause: unknown) => this.host.error(asError(cause)));
	}

	/** The Yjs binding started or stopped (through the property or `startYjsCollaboration`). */
	yjsChanged(session: CollabSession | undefined): void {
		if (session) this.#watch(session, false);
		else {
			const mine = this.#mine;
			this.#mine = undefined;
			this.#unwatch();
			if (mine?.owned) mine.session.destroy();
		}
		this.#changed();
	}

	state(): DocxCollaborationState {
		return this.#watching ? collaborationStateOf(this.#watching.session) : OFF_STATE;
	}

	async #join(options: DocxCollaborationOptions): Promise<void> {
		const epoch = this.#epoch;
		const opened = docxCollaborationStack().openCollaborationSession(options, {
			defaultName: sanitizeUserName(this.host.author(), 'Author'),
			broadcastPrefix: 'ooxml-docx:',
		});
		this.#pending = opened;
		this.#watch(opened.session, opened.owned);
		this.#changed();
		try {
			const create = options.intent !== 'join';
			const allowWithoutSync = create && !opened.session.provider.confirmsSync;
			await this.#until(opened.session, allowWithoutSync);
			if (epoch !== this.#epoch) return;
			if (!this.host.ready()) {
				this.leave();
				return;
			}
			this.#pending = undefined;
			this.#mine = opened;
			this.host.join(opened.session, {
				documentId: options.roomId || opened.session.roomId,
				initializeIfEmpty: create,
				...(allowWithoutSync && !opened.session.synced ? { seedWithoutSync: true } : {}),
			});
		} catch (cause) {
			if (epoch === this.#epoch) this.leave();
			throw cause;
		}
	}

	/** Resolves once the room exchanged state, or (for a mesh creator) once the write gate opened. */
	#until(session: CollabSession, allowWithoutSync: boolean): Promise<void> {
		return new Promise<void>((resolve) => {
			const stops: Array<() => void> = [];
			const done = () => {
				for (const stop of stops) stop();
				this.#cancelWait = undefined;
				resolve();
			};
			const check = () => {
				if (session.synced || (allowWithoutSync && session.gate.isOpen())) done();
			};
			this.#cancelWait = done;
			stops.push(session.on('synced', check), session.on('ready', check));
			check();
		});
	}

	/** Leaves the room; a session the host passed in stays alive, one made here is destroyed. */
	leave(): void {
		this.#epoch++;
		this.#cancelWait?.();
		const pending = this.#pending;
		this.#pending = undefined;
		if (this.#mine) {
			try {
				this.host.leave();
			} finally {
				const mine = this.#mine as Opened | undefined;
				this.#mine = undefined;
				if (mine?.owned) mine.session.destroy();
				// Still watched when the document could not be bound to it.
				if (mine && this.#watching?.session === mine.session) {
					this.#unwatch();
					this.#changed();
				}
			}
		}
		if (pending) {
			this.#unwatch();
			if (pending.owned) pending.session.destroy();
			this.#changed();
		}
	}

	#watch(session: CollabSession, reportErrors: boolean): void {
		if (this.#watching?.session === session) return;
		this.#unwatch();
		const stops = [onCollaborationStateChange(session, () => this.#changed())];
		// A refused update stops sharing, so it is reported whoever owns the session (the bound
		// document leaves refusals to this, since one can come before the document is bound).
		stops.push(
			session.on('error', (error) => {
				if (reportErrors || isUpdateRefusal(error)) this.host.error(error);
			}),
		);
		this.#watching = {
			session,
			stop: () => {
				for (const stop of stops) stop();
			},
		};
	}

	#unwatch(): void {
		this.#watching?.stop();
		this.#watching = undefined;
	}

	#changed(): void {
		this.host.changed(this.state());
	}
}

/**
 * Binds the open document to a synchronized session (the body of `startYjsCollaboration`). When
 * anything throws, the editor has the document it had before, with its undo history. The room is
 * still empty then, or has all of the document: who tries again starts it or joins it. Who joins a
 * room with changes that are not in it is told at once.
 */
export function joinYjs(core: EditorCore, session: CollabSession, options: WordYjsOptions): void {
	if (!core.view) throw new Error('Mount and load the document before starting collaboration.');
	if (core.loading) throw new Error('Wait for the document to finish loading.');
	const { loadGeneration, fileGeneration, revision } = core;
	const { state } = core.view;
	const open = { doc: state.doc, model: core.model, revision };
	const presence = session.awareness.getLocalState();
	const stack = docxCollaborationStack();
	const started = stack.wordRoomStarted(session);
	try {
		bindRoom(core, state, session, options);
	} catch (error) {
		// Whatever was open or on its way for the document goes on with it, and nobody sees a guest.
		Object.assign(core, { loadGeneration, fileGeneration });
		session.awareness.setLocalState(presence);
		if (!started && stack.wordRoomStarted(session)) core.keep(stack.wordRoomContents(session));
		throw error;
	}
	if (!core.collab.yjs!.created) stack.reportReplacedChanges(core, open);
}

function bindRoom(
	core: EditorCore,
	state: EditorState,
	session: CollabSession,
	options: WordYjsOptions,
): void {
	const stack = docxCollaborationStack();
	const { fileLists, model: before } = core;
	// Also as the room will give it back: a model read from the editor can write a drawing otherwise.
	const model = docToModel(state.doc, before);
	const comments = options.initialComments ?? before.comments ?? [];
	// The lists made here so far get ids of the room, before anybody else sees them.
	const seed = stack.withRoomNumbers({ ...model, comments: [...comments] }, fileLists);
	const renumbered = seed.numberingCatalog !== model.numberingCatalog;
	const own = [core.loaded?.model, before, model, ...(renumbered ? [seed] : [])];
	const joining = {
		...options,
		initialMedia: new Map([
			...(options.initialMedia ?? []),
			// What a pasted drawing needs for the save stays here: a room only holds pictures.
			...[...core.inserts.pendingMedia].filter(([, { drawing }]) => !drawing),
		]),
		initialComments: seed.comments ?? [],
	};
	const doc = renumbered ? modelToDoc(seed) : state.doc;
	const takeBack = core.collab.startYjs(session, doc, own, joining, fileLists, seed);
	try {
		if (!core.collab.yjs!.created) core.model = stack.withFileLists(model, fileLists);
		else if (renumbered) core.model = seed;
		if (options.initialComments) core.collab.addOwnMarkup({ comments: seed.comments ?? [] });
		core.loadGeneration++;
		core.fileGeneration++;
		core.detachedState = undefined;
		renderDocument(core);
	} catch (error) {
		takeBack();
		core.model = before;
		core.detachedState = state;
		renderDocument(core);
		throw error;
	} finally {
		core.roleChanged();
	}
}

/**
 * Detaches the Yjs binding, keeping its current content, comments and new picture parts. Leaving
 * always succeeds: when the room's last state cannot be read, the document shown is kept.
 */
export function leaveYjs(core: EditorCore): void {
	const { active, yjs, lists } = core.collab;
	if (!active) return;
	if (yjs && lists) {
		const shown = (core.view?.state ?? core.detachedState)?.doc;
		const keep = (doc: Node) => {
			const model = docToModel(doc, lists.install(core.model), undefined, true);
			core.model = yjs.sharedComments ? { ...model, comments: yjs.comments.all() } : model;
			for (const [name, part] of yjs.media.all()) core.inserts.pendingMedia.set(name, part);
		};
		try {
			keep(yjs.state(schema).doc);
		} catch (error) {
			dispatchDocumentError(core.element, asError(error));
			try {
				if (shown) keep(shown);
			} catch {
				// Reported above.
			}
		}
		core.keep(docxCollaborationStack().wordRoomContents(yjs.session));
	}
	core.collab.stop();
	core.detachedState = undefined;
	if (core.element.isConnected) renderDocument(core);
	core.roleChanged();
}

/** The controller of one editor, reporting through its events and error channel. */
export function roomFor(core: EditorCore): DocxRoom {
	return new DocxRoom({
		ready: () => Boolean(core.view),
		loading: () => core.loading,
		author: () => core.reviewAuthor,
		join: (session, options) => joinYjs(core, session, options),
		leave: () => leaveYjs(core),
		error: (error) => dispatchDocumentError(core.element, error),
		changed: (state) => emit(core.element, 'collaboration-change', state),
	});
}

function asError(error: unknown): Error {
	return error instanceof Error ? error : new Error(String(error));
}
