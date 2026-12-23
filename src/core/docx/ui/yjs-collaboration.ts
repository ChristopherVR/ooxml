import type { Node, Schema } from 'prosemirror-model';
import { Plugin, type Transaction } from 'prosemirror-state';
import { SHARED_DOCUMENT } from './shared-document';
import { isWordYjsRemoteTransaction, rememberYjsSyncKey, wordYjsPluginKey } from './yjs-commands';
import type { CollabSession } from '../../collab/index';
import * as Y from 'yjs';
import { WordYjsMedia } from './yjs-media';
import type { Comment, PendingMediaPart } from '../model';
import { WordYjsComments } from './yjs-comments';
import { wordInlinePropertyCodec } from './inline-run-properties';
import {
	independentCommentAnchors,
	seedEmptyParagraphText,
	seedNewParagraphText,
} from './yjs-bootstrap';
import { addPlacedBlocks, renewMovedBlocks } from './yjs-moved-blocks';
import { guardDeletedNodeSelection } from './yjs-node-selection';
import { jsonFields } from './json-values';
import { LOCAL_DOCUMENT_ATTRIBUTES, wordYjsDocumentAttributes } from './yjs-document-attributes';
import { pageCorrections, usualLayout } from './section-part-data';
import { onlyNumbersNotes, ROOM_LISTS, SharedList } from './yjs-shared-list';
import type { EditorView } from 'prosemirror-view';
import {
	initProseMirrorDoc,
	prosemirrorToYXmlFragment,
	ySyncPlugin,
	ySyncPluginKey,
	defaultDeleteFilter,
	getRelativeSelection,
} from 'y-prosemirror';

export interface WordYjsOptions {
	/** Host identity for the matching source package, including media and opaque parts. */
	documentId: string;
	/**
	 * Only the designated room creator may initialize an empty synchronized room. Two creators
	 * joining one empty room at once each seed it and the room ends up with both bodies, so a host
	 * must designate exactly one creator; a joiner whose room is still empty is rejected instead.
	 */
	initializeIfEmpty?: boolean;
	/**
	 * Lets the creator (`initializeIfEmpty`) join after the session's write gate opened without a
	 * provider sync, as a first peer on a serverless mesh does. A room that has content but whose
	 * peers answered late is then seeded a second time, so the declarative `collaboration` property
	 * sets this only for `intent: 'create'`.
	 */
	seedWithoutSync?: boolean;
	/** New media referenced by the creator's initial snapshot. */
	initialMedia?: ReadonlyMap<string, PendingMediaPart>;
	/** Comment threads from the creator's matching source package. */
	initialComments?: readonly Comment[];
}

export {
	isWordYjsRemoteTransaction,
	wordYjsPluginKey,
	wordYjsRedo,
	wordYjsUndo,
} from './yjs-commands';

export interface WordYjsViewOptions {
	/** DOM hosts supply their own visibility check, including ShadowRoot support. */
	selectionVisible?(view: EditorView): boolean;
}

/** Word-specific ProseMirror mapping over the shared provider/session infrastructure. */
export class WordYjsCollaboration {
	readonly fragment: Y.XmlFragment;
	readonly media: WordYjsMedia;
	private readonly lists: readonly SharedList[];
	/** Whether the room got its text from here: it was empty before. */
	readonly created: boolean;
	readonly comments: WordYjsComments;
	readonly sharedComments: boolean;
	readonly sharedInlineComments: boolean;
	private readonly attributes: Y.Map<unknown>;
	private readonly sourceAttributes: Node['attrs'];
	private readonly roomFormat: ReturnType<typeof wordInlinePropertyCodec>;
	private readonly undoManager: Y.UndoManager;
	private destroyed = false;
	private view: EditorView | undefined;
	/** The blocks put in by the edits that are not in the room yet. */
	private readonly placed = new Set<unknown>();
	private readonly selectionKey = Symbol('word-undo-selection');
	private previousSelection: ReturnType<typeof getRelativeSelection> | null = null;
	private readonly ensureTextContainers = (transaction: Y.Transaction): void => {
		if (
			!transaction.local ||
			transaction.origin === this ||
			![...transaction.changedParentTypes.keys()].some((type) => Object.is(type, this.fragment)) ||
			!this.session.canWrite()
		)
			return;
		this.session.doc.transact(() => seedEmptyParagraphText(this.fragment), this);
	};

	constructor(
		readonly session: CollabSession,
		initial: Node,
		options: WordYjsOptions,
	) {
		if (
			!session.synced &&
			!(options.seedWithoutSync && options.initializeIfEmpty && session.gate.isOpen())
		)
			throw new Error('Wait for initial provider synchronization before joining Word.');
		if (!options.documentId.trim()) throw new Error('A matching source documentId is required.');
		rememberYjsSyncKey(ySyncPluginKey);
		this.fragment = session.doc.getXmlFragment('docx:body');
		this.media = new WordYjsMedia(session);
		this.attributes = session.doc.getMap('docx:attributes');
		this.lists = ROOM_LISTS.map((name) => new SharedList(this.attributes, name, this.fragment));
		const identity = session.doc.getMap<string>('docx:identity');
		this.created = !identity.has('documentId');
		this.sourceAttributes = initial.attrs;
		const format = wordInlinePropertyCodec(initial.type.schema);
		this.roomFormat = format;
		this.comments = new WordYjsComments(
			session,
			() => !this.destroyed && this.sharedComments,
			() => this.stopCapturing(),
			this.fragment,
			(action) => this.commitWithText(action),
			() => this.sharedInlineComments,
		);
		if (this.created) {
			if (!options.initializeIfEmpty || !session.canWrite() || this.fragment.length)
				throw new Error('The Word room has not been initialized by its designated creator.');
			session.doc.transact(() => {
				for (const [name, part] of options.initialMedia ?? []) this.media.publish(name, part);
				identity.set('documentId', options.documentId);
				identity.set('format', format);
				identity.set(
					'comments',
					format === 'word-yjs-v3' ? 'inline-relative-v1' : 'independent-v1',
				);
				for (const comment of options.initialComments ?? []) {
					this.comments.records.set(comment.id, { ...comment });
					if (comment.resolved !== undefined)
						this.comments.resolved.set(comment.id, comment.resolved);
				}
				for (const [key, value] of Object.entries(initial.attrs))
					if (!LOCAL_DOCUMENT_ATTRIBUTES.has(key)) this.attributes.set(key, value);
				const layout = initial.attrs.sections ? undefined : usualLayout(initial);
				if (layout) this.attributes.set('sections', layout);
				prosemirrorToYXmlFragment(independentCommentAnchors(initial), this.fragment);
				seedEmptyParagraphText(this.fragment);
				if (format === 'word-yjs-v3') {
					const { doc, mapping } = initProseMirrorDoc(this.fragment, initial.type.schema);
					this.comments.inlineAnchors.seed(doc, mapping);
				}
			}, this);
		} else if (identity.get('documentId') !== options.documentId) {
			throw new Error('Load the matching source package before joining this Word room.');
		} else if (identity.get('format') !== format) {
			throw new Error('Unsupported Word collaboration room format.');
		}
		this.sharedComments =
			identity.get('comments') === 'independent-v1' ||
			identity.get('comments') === 'inline-relative-v1';
		this.sharedInlineComments =
			format === 'word-yjs-v3' && identity.get('comments') === 'inline-relative-v1';
		this.undoManager = new Y.UndoManager(
			[
				this.fragment,
				this.attributes,
				...this.lists.map(({ records }) => records),
				this.comments.records,
				this.comments.resolved,
				this.comments.deleted,
				this.comments.inlineAnchors.ranges,
			],
			{
				trackedOrigins: new Set([ySyncPluginKey]),
				deleteFilter: (item) => defaultDeleteFilter(item, new Set(['paragraph'])),
				captureTransaction: (transaction) =>
					transaction.meta.get('addToHistory') !== false && !onlyNumbersNotes(transaction),
			},
		);
		session.doc.on('afterTransaction', this.ensureTextContainers);
	}

	/** The comment update follows its text edit in a microtask. Only this synchronous
	 * transaction can exceed the typing interval. Explicit capture breaks still apply. */
	private commitWithText(action: (transaction: Y.Transaction) => void): void {
		const timeout = this.undoManager.captureTimeout;
		try {
			this.undoManager.captureTimeout = Infinity;
			this.session.doc.transact(action, ySyncPluginKey);
		} finally {
			this.undoManager.captureTimeout = timeout;
		}
	}

	/** Fresh plugins per live view; the Y.Doc and local undo history survive view teardown. */
	state(schema: Schema, options: WordYjsViewOptions = {}): { doc: Node; plugins: Plugin[] } {
		if (this.destroyed) throw new Error('The Word Yjs binding has been destroyed.');
		if (wordInlinePropertyCodec(schema) !== this.roomFormat)
			throw new Error('Unsupported Word collaboration schema for this room format.');
		const { doc, mapping } = initProseMirrorDoc(this.fragment, schema);
		const lists = this.lists.map((list) => [list.attribute, list.value()] as const);
		const attributes: Node['attrs'] = {
			...this.sourceAttributes,
			...jsonFields({
				...this.attributes.toJSON(),
				...Object.fromEntries(lists.filter(([, value]) => value !== undefined)),
			}),
		};
		return {
			doc: schema.topNodeType.create(
				{ ...attributes, ...pageCorrections(attributes), commentThreads: null },
				(this.sharedInlineComments ? this.comments.inlineAnchors.project(doc, mapping) : doc)
					.content,
			),
			plugins: [
				ySyncPlugin(this.fragment, { mapping }),
				wordYjsDocumentAttributes(
					this.attributes,
					() => this.session.canWrite(),
					this.lists,
					(action) => this.commitWithText(action),
				),
				...(this.sharedInlineComments ? [this.comments.inlineAnchors.plugin()] : []),
				new Plugin({
					key: wordYjsPluginKey,
					...SHARED_DOCUMENT,
					state: {
						init: () => this,
						apply: (tr, value, oldState, state) => {
							if (!isWordYjsRemoteTransaction(tr)) addPlacedBlocks(tr, this.placed);
							const binding = ySyncPluginKey.getState(state)?.binding;
							if (binding) this.previousSelection = getRelativeSelection(binding, oldState);
							return value;
						},
					},
					filterTransaction: (tr) =>
						!tr.docChanged ||
						isWordYjsRemoteTransaction(tr) ||
						(!this.destroyed && this.session.canWrite()),
					view: (view) => {
						this.view = view;
						const binding = ySyncPluginKey.getState(view.state)?.binding;
						const unguard = binding
							? guardDeletedNodeSelection(this.session.doc, view, binding)
							: () => {};
						const originalVisibility = binding?._isDomSelectionInView;
						if (binding && options.selectionVisible)
							binding._isDomSelectionInView = () => options.selectionVisible!(view);
						const write = binding?._prosemirrorChanged;
						if (binding && write)
							binding._prosemirrorChanged = (doc: Node) =>
								this.session.doc.transact((transaction) => {
									const writes = this.session.canWrite();
									const { store, clientID } = transaction.doc;
									const clock = Y.getState(store, clientID);
									if (writes) renewMovedBlocks(this.fragment, doc, binding.mapping, this.placed);
									this.placed.clear();
									write.call(binding, doc);
									// Here, not after: undo leaves a paragraph with a text it did not put in.
									if (writes) seedNewParagraphText(transaction, clock);
								}, ySyncPluginKey);
						const added = ({ stackItem }: { stackItem: { meta: Map<unknown, unknown> } }) => {
							const binding = ySyncPluginKey.getState(view.state)?.binding;
							if (binding) stackItem.meta.set(this.selectionKey, this.previousSelection);
						};
						const popped = ({ stackItem }: { stackItem: { meta: Map<unknown, unknown> } }) => {
							const binding = ySyncPluginKey.getState(view.state)?.binding;
							if (binding)
								binding.beforeTransactionSelection =
									stackItem.meta.get(this.selectionKey) ?? binding.beforeTransactionSelection;
						};
						this.undoManager.on('stack-item-added', added);
						this.undoManager.on('stack-item-popped', popped);
						const refresh = () => view.dispatch(view.state.tr.setMeta('word-yjs-status', true));
						const unsubscribe = ['status', 'synced', 'ready'].map((event) =>
							this.session.on(event as 'status' | 'synced' | 'ready', refresh),
						);
						return {
							destroy: () => {
								if (this.view === view) this.view = undefined;
								unguard();
								if (binding && write) binding._prosemirrorChanged = write;
								if (binding && originalVisibility)
									binding._isDomSelectionInView = originalVisibility;
								for (const off of unsubscribe) off();
								this.undoManager.off('stack-item-added', added);
								this.undoManager.off('stack-item-popped', popped);
							},
						};
					},
				}),
			],
		};
	}

	/** Provider reconnects do not replace the document or discard local history. */
	reconnect(): void {
		this.session.reconnect();
	}
	resync(): boolean {
		return this.session.resync();
	}
	undo(): boolean {
		return this.stepHistory(() => this.undoManager.undo());
	}
	redo(): boolean {
		return this.stepHistory(() => this.undoManager.redo());
	}
	/** Undoes or redoes, then lets the editor's plugins put right what others keep beside the text. */
	private stepHistory(step: () => unknown): boolean {
		if (this.destroyed || !this.session.canWrite()) return false;
		const { view } = this;
		const before = view?.state.doc;
		if (step() === null) return false;
		if (view && before && !view.isDestroyed)
			for (const { spec } of view.state.plugins) {
				const tr: Transaction | null | undefined = spec.afterRoomUndo?.(before, view.state);
				if (tr) view.dispatch(tr);
			}
		return true;
	}
	stopCapturing(): void {
		this.undoManager.stopCapturing();
	}
	canUndo(): boolean {
		return !this.destroyed && this.session.canWrite() && this.undoManager.canUndo();
	}
	canRedo(): boolean {
		return !this.destroyed && this.session.canWrite() && this.undoManager.canRedo();
	}
	destroy(): void {
		if (this.destroyed) return;
		this.destroyed = true;
		this.session.doc.off('afterTransaction', this.ensureTextContainers);
		this.undoManager.destroy();
	}
}
