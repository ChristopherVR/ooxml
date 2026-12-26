import { emit } from './events';
import type { EditorView } from 'prosemirror-view';
import type {
	CollaborationClient,
	CollaborationConfig,
	StepBatch,
	WordYjsCollaboration,
	WordYjsOptions,
} from 'ooxml-core/docx/ui';
import { createCollaborationIdGenerator, type OwnMarkup } from 'ooxml-core/docx/ui';
import type { DocumentModel } from 'ooxml-core/docx';
import type { SharedTables } from 'ooxml-core/docx/shared-content';
import type { ListSource, WordYjsLists } from 'ooxml-core/docx/shared-lists';
import type { EditorPresence } from './editor-presence';
import type { CollabSession } from 'ooxml-core/collab/light';
import type { Node } from 'prosemirror-model';
import { docxCollaborationStack } from './collaboration-loader';
import { checkSharedBodies } from './model-adapter';
import type { SharedDrawings } from './shared-save';

/**
 * One editor's collaboration state: step client, presence and collaborative id generator. Their
 * classes come from the collaboration stack (`collaboration-loader.ts`), loaded before a start.
 */
export class CollaborationSession {
	client?: CollaborationClient | undefined;
	yjs?: WordYjsCollaboration | undefined;
	/** The lists made in the room of `yjs`. */
	lists?: WordYjsLists | undefined;
	/** What this person added to tables and took out of them in the session. */
	tables?: SharedTables | undefined;
	presence?: EditorPresence | undefined;
	ids?: ((kind: string) => string) | undefined;
	/** Called after a Yjs binding starts (with its session) or stops (undefined). */
	onYjsChange?: ((session: CollabSession | undefined) => void) | undefined;
	/**
	 * The markup the document had before it was first shared; undefined for one that never was. It
	 * stays after a session, as what co-authors put in the document does.
	 */
	ownMarkup?: OwnMarkup | undefined;
	/** Whether others could write in the document: what they left stays in it after they are gone. */
	shared = false;
	/** Whose the drawings of a document with `ownMarkup` are, for its saves. */
	drawings?: SharedDrawings | undefined;
	private sendScheduled = false;

	constructor(
		private readonly element: HTMLElement,
		private readonly getView: () => EditorView | undefined,
	) {}

	get active(): boolean {
		return Boolean(this.client || this.yjs);
	}

	private stack() {
		const stack = docxCollaborationStack();
		checkSharedBodies(stack.sharedBody, stack.sharedSettings);
		this.shared = true;
		return stack;
	}

	/** Counts the markup in `model`, given by the host, as the document's own. */
	addOwnMarkup(model: Partial<DocumentModel>): void {
		if (!this.ownMarkup) return;
		this.ownMarkup = new Set([...this.ownMarkup, ...docxCollaborationStack().ownMarkup(model)]);
		this.drawings?.addOwn(model);
	}

	private noteOwn(models: readonly (DocumentModel | undefined)[]): void {
		if (this.ownMarkup) return;
		const stack = docxCollaborationStack();
		this.ownMarkup = stack.ownMarkup(...models);
		this.drawings = new stack.SharedDrawings(models);
	}

	/** Starts a step session for the document `own` describes: as it was read, and as it is now. */
	start(config: CollaborationConfig, own: readonly (DocumentModel | undefined)[]): void {
		if (this.active) throw new Error('Stop the current collaboration session first.');
		const stack = this.stack();
		this.noteOwn(own);
		stack.provideStoryMerge(stack.mergeStories);
		this.client = new stack.CollaborationClient(config);
		this.tables = new stack.SharedTables();
		this.presence = new stack.EditorPresence(config, this.element, this.getView);
		this.ids = createCollaborationIdGenerator(config.clientId);
	}

	/**
	 * Starts a session in a room: all of it, or nothing when something throws. Returns what takes it
	 * back, for a document that cannot be shown after this.
	 */
	startYjs(
		session: CollabSession,
		doc: Node,
		own: readonly (DocumentModel | undefined)[],
		options: WordYjsOptions,
		/** The file that everybody in the room loaded. */
		file?: ListSource,
		/** The document as `doc` has it, whose lists go into a room that starts with it. */
		seed?: DocumentModel,
	): () => void {
		if (this.active) throw new Error('Stop the current collaboration session first.');
		const { shared, ownMarkup, drawings } = this;
		const takeBack = () => {
			this.stop();
			Object.assign(this, { shared, ownMarkup, drawings });
		};
		try {
			const stack = this.stack();
			// Before the first content of a co-author is in the document.
			this.noteOwn(own);
			const lists = new stack.WordYjsLists(session, file);
			this.tables = new stack.SharedTables();
			this.lists = lists;
			// Text whose lists come later would lose them for everybody if this failed in between.
			this.yjs = new stack.WordYjsCollaboration(
				session,
				doc,
				{ ...options, stories: (room) => new stack.RoomStories(room) },
				(room) => {
					const target = room === session ? lists : new stack.WordYjsLists(room, file);
					if (seed) target.publish(seed);
				},
			);
			session.awareness.setLocalStateField('user', {
				name: session.identity.userName,
				color: session.identity.userColor,
			});
			this.ids = createCollaborationIdGenerator(String(session.clientId));
			this.onYjsChange?.(session);
		} catch (error) {
			takeBack();
			throw error;
		}
		return takeBack;
	}

	stop(): void {
		const hadYjs = Boolean(this.yjs);
		this.yjs?.destroy();
		this.yjs = undefined;
		this.lists?.destroy();
		this.lists = undefined;
		this.client = undefined;
		this.tables = undefined;
		this.presence?.leave();
		this.presence = undefined;
		this.ids = undefined;
		if (hadYjs) this.onYjsChange?.(undefined);
	}

	/** Coalesces pending steps into one `collaboration-send` event per microtask. */
	scheduleSend(pending: () => StepBatch | null): void {
		if (!this.client || this.sendScheduled) return;
		this.sendScheduled = true;
		queueMicrotask(() => {
			this.sendScheduled = false;
			if (!this.element.isConnected) return;
			const batch = pending();
			if (batch) emit(this.element, 'collaboration-send', batch);
		});
	}
}
