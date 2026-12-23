import * as Y from 'yjs';
import type { CollabSession } from '../../collab/index';
import { newCommentFormat } from '../comment-runs';
import type { Comment, CommentDisplayRun } from '../model';
import type { EditorView } from 'prosemirror-view';
import { ySyncPluginKey } from 'y-prosemirror';
import { addComment, editCommentText } from './comment-commands';
import { checkedComments } from './comment-history';
import type { CommentThreadStore } from './comment-lifecycle';
import { WordYjsInlineCommentAnchors } from './yjs-inline-comment-anchors';

/** Independent records avoid replacing a whole thread when two authors reply offline.
 * Deletion hides concurrent replies until the root is explicitly restored by undo. */
export class WordYjsComments {
	readonly records: Y.Map<Comment>;
	readonly resolved: Y.Map<boolean>;
	readonly deleted: Y.Map<boolean>;
	readonly inlineAnchors: WordYjsInlineCommentAnchors;
	constructor(
		private readonly session: CollabSession,
		private readonly writable: () => boolean,
		private readonly stopCapturing: () => void,
		private readonly fragment: Y.XmlFragment,
		private readonly commitWithText: (action: () => void) => void,
		private readonly inlineEnabled: () => boolean = () => false,
	) {
		this.records = session.doc.getMap('docx:comments');
		this.resolved = session.doc.getMap('docx:comments:resolved');
		this.deleted = session.doc.getMap('docx:comments:deleted');
		this.inlineAnchors = new WordYjsInlineCommentAnchors(fragment, this.deleted);
	}

	/** A record that is a comment: a co-author's editor can store anything. */
	private record(id: string): Comment | undefined {
		return checkedComments(this.records.get(id))[0];
	}

	/** Starts a thread: also a reply that came from a file without the comment it answers. */
	private isRoot({ parentId }: Comment): boolean {
		return !parentId || !this.record(parentId);
	}

	all(): Comment[] {
		const visible = (comment: Comment): boolean => {
			if (this.deleted.get(comment.id)) return false;
			if (this.isRoot(comment)) return true;
			const root = this.record(comment.parentId!)!;
			return this.isRoot(root) && !this.deleted.get(root.id);
		};
		return [...this.records.values()]
			.flatMap(checkedComments)
			.filter(visible)
			.sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0))
			.map((comment) => ({
				...comment,
				...(this.resolved.has(comment.id)
					? { resolved: this.resolved.get(comment.id) === true }
					: {}),
			}));
	}

	onChange(listener: () => void): () => void {
		const types = [this.records, this.resolved, this.deleted];
		for (const type of types) type.observe(listener);
		return () => {
			for (const type of types) type.unobserve(listener);
		};
	}

	private change(action: () => void): boolean {
		if (!this.writable() || !this.session.canWrite()) return false;
		this.stopCapturing();
		try {
			this.session.doc.transact(action, ySyncPluginKey);
		} finally {
			this.stopCapturing();
		}
		return true;
	}

	add(
		view: EditorView,
		author: string,
		text: string,
		idGenerator: (kind: string) => string,
		runs?: readonly CommentDisplayRun[],
	): Comment | null {
		if (!view.editable || ySyncPluginKey.getState(view.state)?.type !== this.fragment) return null;
		const id = idGenerator('comment');
		if (!id || this.records.has(id)) return null;
		let added: Comment | null = null;
		this.change(() => {
			const elements = this.inlineEnabled() && this.inlineAnchors.add(view.state, id);
			added = addComment(view, author, text, () => id, false, runs);
			if (!added && elements)
				added = { id, author, text, ...newCommentFormat(text, runs), resolved: false };
			if (added) this.records.set(id, added);
		});
		return added;
	}

	reply(
		parentId: string,
		author: string,
		text: string,
		idGenerator: (kind: string) => string,
		runs?: readonly CommentDisplayRun[],
	): boolean {
		const root = this.record(parentId);
		if (!root || !this.isRoot(root) || this.deleted.get(parentId)) return false;
		const id = idGenerator('comment');
		if (!id || this.records.has(id)) return false;
		return this.change(() =>
			this.records.set(id, { id, parentId, author, text, ...newCommentFormat(text, runs) }),
		);
	}

	edit(
		id: string,
		author: string,
		previous: string,
		text: string,
		runs?: readonly CommentDisplayRun[],
	): boolean {
		const current = this.record(id);
		if (!current || this.deleted.get(id)) return false;
		if (this.deleted.get(current.parentId ?? id)) return false;
		const changed = editCommentText(current, author, previous, text, runs);
		return !!changed && this.change(() => this.records.set(id, changed));
	}

	resolve(id: string, resolved: boolean): boolean {
		const root = this.record(id);
		if (!root || !this.isRoot(root) || this.deleted.get(id)) return false;
		return this.change(() => this.resolved.set(id, resolved));
	}

	/**
	 * The room's threads for `commentLifecyclePlugin`, which deletes a comment with the last of its
	 * text and copies one with pasted text. Its changes join the edit's undo step: they are made
	 * through the binding so a slow view update cannot split the undo step.
	 */
	threadStore(newId?: (kind: string) => string): CommentThreadStore {
		return {
			threads: () => (this.writable() ? this.all() : undefined),
			commit: (next, previous, paste) => {
				if (!this.writable() || !this.session.canWrite()) return;
				const kept = new Set(next.map((comment) => comment.id));
				const known = new Set(previous.map((comment) => comment.id));
				this.commitWithText(() => {
					for (const { id } of previous) if (!kept.has(id)) this.deleted.set(id, true);
					for (const comment of next) {
						if (known.has(comment.id) || this.records.has(comment.id)) continue;
						const { resolved, ...record } = comment;
						this.records.set(comment.id, record);
						const positions = paste?.positions.get(comment.id);
						if (paste && positions && this.inlineEnabled())
							this.inlineAnchors.addPasted(paste.state, comment.id, positions);
						if (resolved !== undefined) this.resolved.set(comment.id, resolved);
					}
				});
			},
			...(newId && { newId: () => newId('comment') }),
		};
	}

	delete(view: EditorView, id: string): boolean {
		if (
			!view.editable ||
			ySyncPluginKey.getState(view.state)?.type !== this.fragment ||
			!this.records.has(id) ||
			this.deleted.get(id)
		)
			return false;
		return this.change(() => {
			removeSharedAnchor(this.fragment, id);
			this.deleted.set(id, true);
		});
	}
}

/** Format only this anchor's Yjs attribute. Replacing a PM mark set also
 * reasserts the remaining anchors, which can revive a concurrent deletion. */
function removeSharedAnchor(fragment: Y.XmlFragment, id: string): void {
	for (const [index, child] of [...fragment.toArray().entries()].reverse()) {
		if (child instanceof Y.XmlElement) {
			if (child.nodeName === 'commentPoint' && child.getAttribute('id') === id)
				fragment.delete(index, 1);
			else removeSharedAnchor(child, id);
		} else if (child instanceof Y.XmlText) {
			let offset = 0;
			for (const part of child.toDelta()) {
				const length = typeof part.insert === 'string' ? part.insert.length : 1;
				for (const [key, attrs] of Object.entries(part.attributes ?? {})) {
					if (
						key.startsWith('comment--') &&
						Array.isArray((attrs as { ids?: unknown }).ids) &&
						(attrs as { ids: unknown[] }).ids.includes(id)
					)
						child.format(offset, length, { [key]: null });
				}
				offset += length;
			}
		}
	}
}
