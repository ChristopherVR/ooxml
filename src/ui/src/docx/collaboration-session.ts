import { emit } from './events';
import type { EditorView } from 'prosemirror-view';
import type {
	CollaborationClient,
	CollaborationConfig,
	StepBatch,
	WordYjsCollaboration,
	WordYjsOptions,
} from 'ooxml-core/docx/ui';
import { createCollaborationIdGenerator } from 'ooxml-core/docx/ui';
import type { EditorPresence } from './editor-presence';
import type { CollabSession } from 'ooxml-core/collab/light';
import type { Node } from 'prosemirror-model';
import { docxCollaborationStack } from './collaboration-loader';

/**
 * One editor's collaboration state: step client, presence and collaborative id generator. Their
 * classes come from the collaboration stack (`collaboration-loader.ts`), loaded before a start.
 */
export class CollaborationSession {
	client?: CollaborationClient | undefined;
	yjs?: WordYjsCollaboration | undefined;
	presence?: EditorPresence | undefined;
	ids?: ((kind: string) => string) | undefined;
	/** Called after a Yjs binding starts (with its session) or stops (undefined). */
	onYjsChange?: ((session: CollabSession | undefined) => void) | undefined;
	private sendScheduled = false;

	constructor(
		private readonly element: HTMLElement,
		private readonly getView: () => EditorView | undefined,
	) {}

	get active(): boolean {
		return Boolean(this.client || this.yjs);
	}

	start(config: CollaborationConfig): void {
		if (this.active) throw new Error('Stop the current collaboration session first.');
		const stack = docxCollaborationStack();
		this.client = new stack.CollaborationClient(config);
		this.presence = new stack.EditorPresence(config, this.element, this.getView);
		this.ids = createCollaborationIdGenerator(config.clientId);
	}

	startYjs(session: CollabSession, doc: Node, options: WordYjsOptions): void {
		if (this.active) throw new Error('Stop the current collaboration session first.');
		this.yjs = new (docxCollaborationStack().WordYjsCollaboration)(session, doc, options);
		session.awareness.setLocalStateField('user', {
			name: session.identity.userName,
			color: session.identity.userColor,
		});
		this.ids = createCollaborationIdGenerator(String(session.clientId));
		this.onYjsChange?.(session);
	}

	stop(): void {
		const hadYjs = Boolean(this.yjs);
		this.yjs?.destroy();
		this.yjs = undefined;
		this.client = undefined;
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
