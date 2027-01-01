// Comments follow their text as Word's do (range-rules.ts): an edit that takes away the last of a
// comment's anchors deletes the comment and its replies, in the same undo step (cut text keeps its
// comment, which a paste puts back); a paste of text that holds a whole comment range copies it.
// The threads are the document's own (`commentThreads`, undone with the text) or a collaboration
// room's (`CommentThreadStore`, committed once the edit is applied, in the same undo step).
import type { Node } from 'prosemirror-model';
import { Plugin, PluginKey, type EditorState, type Transaction } from 'prosemirror-state';
import { isHistoryTransaction } from 'prosemirror-history';
import { CARRIES_ANCHORS_META } from './anchor-mapping';
import { commentIdsFromNode } from './comment-anchors';
import { hasInlineRunAttributes } from './inline-formatting';
import { commentThreadsFromDoc, setCommentThreads } from './comment-history';
import { fromRoom, isPasteOrDrop, pastedRanges } from './pasted-ranges';
import { DERIVED_TRANSACTION_META, trackChangesPluginKey } from './track-changes-mode';
import type { Comment } from '../model';

/**
 * On an edit that puts a copy of content beside it: the ids of the comments that go with the copy,
 * which get a thread of their own as a pasted comment does.
 */
export const COPIED_COMMENTS_META = 'docx-copied-comments';

export type PastedInlineComments = ReadonlyMap<string, readonly number[]>;

/** Comment threads kept outside the document, such as a collaboration room's. */
export interface CommentThreadStore {
	/** The threads, or undefined when none are kept (the plugin then leaves comments alone). */
	threads(state: EditorState): readonly Comment[] | undefined;
	/**
	 * Makes the change from `previous` to `next` (deleted and added threads), after the edit that
	 * made it is applied; threads in neither, such as a coauthor's new one, stay.
	 */
	commit(
		next: readonly Comment[],
		previous: readonly Comment[],
		paste?: { state: EditorState; positions: PastedInlineComments },
	): void;
	/** A new comment id for a pasted copy. */
	newId?(): string;
}

/** The comment ids anchored in `from..to` of `doc`. */
function anchoredBetween(doc: Node, from: number, to: number, into = new Set<string>()) {
	doc.nodesBetween(Math.max(0, from), Math.min(doc.content.size, to), (node) => {
		for (const id of commentIdsFromNode(node)) into.add(id);
	});
	return into;
}

/** Every comment id anchored anywhere in `doc`. */
function anchored(doc: Node): Set<string> {
	return anchoredBetween(doc, 0, doc.content.size);
}

/** The ids anchored in text a transaction replaced, read from the document before each step. */
function touched(transactions: readonly Transaction[]): Set<string> {
	const ids = new Set<string>();
	for (const tr of transactions)
		tr.steps.forEach((step, index) => {
			const before = tr.docs[index]!;
			step.getMap().forEach((from, to) => {
				if (to > from) anchoredBetween(before, from, to, ids);
			});
		});
	return ids;
}

/** Characters (an atom counts as one) anchored to each comment in `from..to` of `doc`. */
function coverage(doc: Node, from: number, to: number, into = new Map<string, number>()) {
	doc.nodesBetween(Math.max(0, from), Math.min(doc.content.size, to), (node, pos) => {
		if (!node.isInline) return;
		const length = node.isText ? Math.min(to, pos + node.nodeSize) - Math.max(from, pos) : 1;
		for (const id of commentIdsFromNode(node)) into.set(id, (into.get(id) ?? 0) + length);
	});
	return into;
}

/** The comments that `from`..`to` of `doc` holds all anchored text of: Word copies only those. */
export function wholeComments(doc: Node, from: number, to: number): ReadonlySet<string> {
	const all = coverage(doc, 0, doc.content.size);
	const whole = [...coverage(doc, from, to)].filter(([id, count]) => count === all.get(id));
	return new Set(whole.map(([id]) => id));
}

/** How a paste brings the comments of text that was copied from another document. */
export interface PastedComments {
	/** The threads the document has; undefined where comments are left alone. */
	threads(state: EditorState): readonly Comment[] | undefined;
	newId(): string;
	/** The threads of the paste about to be made: those it really anchors are added with it. */
	bring(threads: readonly Comment[]): void;
}

/** The comments of the editor with `state`; undefined where it keeps none (a header or a note). */
export const pastedCommentsOf = (state: EditorState): PastedComments | undefined =>
	state.plugins.find((plugin) => plugin.spec.pastedComments)?.spec.pastedComments;

let pasteSerial = 0;

/**
 * Word copies a comment with copied text that holds all of its range, and leaves it behind when
 * only part of the range was copied. A pasted comment still anchored elsewhere is renamed to a
 * new comment with a copy of the thread, or taken off the pasted text.
 */
function pasteComments(
	tr: Transaction,
	transactions: readonly Transaction[],
	threads: readonly Comment[],
	newId: () => string,
	inline: Map<string, number[]>,
): Comment[] | undefined {
	const copied = new Set<string>(
		transactions.flatMap((item) => (item.getMeta(COPIED_COMMENTS_META) as string[]) ?? []),
	);
	const ranges = pastedRanges(
		transactions,
		(item) =>
			item.getMeta('uiEvent') === 'paste' || item.getMeta(COPIED_COMMENTS_META) !== undefined,
	);
	if (!ranges.length) return undefined;
	const doc = tr.doc;
	const inside = new Map<string, number>();
	for (const { from, to } of ranges) coverage(doc, from, to, inside);
	if (!inside.size) return undefined;
	const total = coverage(doc, 0, doc.content.size);
	const renamed = new Map<string, string | null>();
	for (const [id, count] of inside) {
		const outside = (total.get(id) ?? 0) - count;
		if (outside <= 0) continue;
		const thread = threads.find((comment) => comment.id === id);
		renamed.set(id, (outside === count || copied.has(id)) && thread ? newId() : null);
	}
	if (!renamed.size) return undefined;
	const commentMark = doc.type.schema.marks.comment;
	for (const { from, to } of ranges)
		doc.nodesBetween(from, to, (node, pos) => {
			if (node.type.name === 'commentPoint' && renamed.has(node.attrs.id as string)) {
				const id = renamed.get(node.attrs.id as string);
				const at = tr.mapping.map(pos);
				if (id) tr.setNodeMarkup(at, undefined, { ...node.attrs, id });
				else tr.delete(at, at + node.nodeSize);
				return;
			}
			if (node.isInline && hasInlineRunAttributes(node)) {
				const ids = commentIdsFromNode(node);
				if (!ids.some((id) => renamed.has(id))) return;
				const next = ids.flatMap((id) => (renamed.has(id) ? (renamed.get(id) ?? []) : [id]));
				const at = tr.mapping.map(pos);
				// The imported basis owns the local anchor. Leave individual
				// formatting overrides and the object's identity alone.
				const format: Record<string, unknown> =
					typeof node.attrs.format === 'string' ? JSON.parse(node.attrs.format) : {};
				if (next.length) format.commentIds = next;
				else delete format.commentIds;
				tr.setNodeAttribute(
					at,
					'format',
					Object.keys(format).length ? JSON.stringify(format) : null,
				);
				for (const mark of node.marks)
					if (mark.type.name === 'inlineCommentAnchors' || mark.type === commentMark)
						tr.removeNodeMark(at, mark);
				for (const id of next) {
					const positions = inline.get(id) ?? [];
					positions.push(at);
					inline.set(id, positions);
				}
				return;
			}
			if ((!node.isText && node.type.name !== 'hardBreak') || !commentMark) return;
			const start = tr.mapping.map(Math.max(from, pos));
			const end = tr.mapping.map(Math.min(to, pos + node.nodeSize));
			for (const mark of node.marks) {
				if (mark.type !== commentMark) continue;
				const ids = mark.attrs.ids as string[];
				if (!ids.some((id) => renamed.has(id))) continue;
				const next = ids.flatMap((id) => (renamed.has(id) ? (renamed.get(id) ?? []) : [id]));
				tr.removeMark(start, end, mark);
				if (next.length) tr.addMark(start, end, commentMark.create({ ids: next }));
			}
		});
	const copies: Comment[] = [];
	const duplicate = (comment: Comment, id: string): Comment => ({
		...comment,
		id,
		...(!comment.contentXml && { copiedFromId: comment.copiedFromId ?? comment.id }),
	});
	for (const [id, copy] of renamed) {
		if (!copy) continue;
		for (const comment of threads)
			if (comment.id === id) copies.push(duplicate(comment, copy));
			else if (comment.parentId === id)
				copies.push({ ...duplicate(comment, `${copy}-${comment.id}`), parentId: copy });
	}
	return [...threads, ...copies];
}

/** What an edit does to the threads: those it leaves, those there were, and the pasted anchors. */
interface Change {
	next: readonly Comment[];
	previous: readonly Comment[];
	inline: PastedInlineComments;
}

/** No change, when Track Changes put the text back whose comments `change` takes away. */
function keptByTracking(
	transactions: readonly Transaction[],
	change: Change | null | undefined,
	{ doc }: EditorState,
): Change | undefined {
	const tracked = transactions.some(
		(tr) => (tr.getMeta(trackChangesPluginKey) as { replay?: boolean } | undefined)?.replay,
	);
	if (!tracked || !change || change.next.length >= change.previous.length) return undefined;
	const left = new Set(change.next.map(({ id }) => id));
	const there = anchored(doc);
	return change.previous.some(({ id }) => !left.has(id) && there.has(id))
		? { ...change, next: change.previous }
		: undefined;
}

const pasteId = () => `dve-comment-paste-${Date.now().toString(36)}-${++pasteSerial}`;

// The room can commit the threads once it has written this exact editor
// state, before an isolated command closes its undo step.
const pendingThreads = new WeakMap<EditorState, () => void>();
export function commitPendingComments(state: EditorState): void {
	const commit = pendingThreads.get(state);
	if (!commit) return;
	pendingThreads.delete(state);
	commit();
}

/**
 * Deletes and copies comments with their text (see the top of this file), keeping the threads in
 * the document or, given a `store`, in the store.
 */
export function commentLifecyclePlugin(store?: CommentThreadStore): Plugin {
	const threadsOf = (state: EditorState) =>
		store ? store.threads(state) : commentThreadsFromDoc(state.doc);
	const key = new PluginKey<Change | null>('docx-comment-lifecycle');
	let brought: readonly Comment[] = [];
	const pastedComments: PastedComments = {
		threads: threadsOf,
		newId: store?.newId ?? pasteId,
		bring: (threads) => {
			brought = threads;
		},
	};
	/** The brought threads that `doc` anchors; `inline` gets where its objects have them. */
	const arrived = (doc: Node, inline: Map<string, number[]>): Comment[] => {
		if (!brought.length) return [];
		const there = anchored(doc);
		const threads = brought.filter(({ id, parentId }) => there.has(parentId ?? id));
		const roots = new Set(threads.map(({ id }) => id));
		doc.descendants((node, pos) => {
			if (!node.isInline || node.isText || !hasInlineRunAttributes(node)) return;
			for (const id of commentIdsFromNode(node))
				if (roots.has(id)) inline.set(id, [...(inline.get(id) ?? []), pos]);
		});
		return threads;
	};
	return new Plugin<Change | null>({
		key,
		pastedComments,
		// The threads an edit leaves, for the store to commit once the edit is applied.
		state: {
			init: (): Change | null => null,
			apply: (tr, value) => (tr.getMeta(key) as Change | undefined) ?? value,
		},
		view: () => {
			let committed: Change | null = null;
			return {
				update: (view) => {
					const change = key.getState(view.state);
					if (!store || !change || change === committed) return;
					committed = change;
					// After the view and the room have taken the edit, as part of its undo step.
					const state = view.state;
					pendingThreads.set(state, () => {
						const paste =
							change.inline.size && !view.isDestroyed && view.state.doc === state.doc
								? { state, positions: change.inline }
								: undefined;
						store.commit(change.next, change.previous, paste);
					});
					// Also support a store without a synchronous body binding.
					queueMicrotask(() => commitPendingComments(state));
				},
			};
		},
		appendTransaction(transactions, oldState, newState) {
			if (
				!transactions.some((tr) => tr.docChanged) ||
				transactions.some(
					(tr) =>
						isHistoryTransaction(tr) ||
						fromRoom(tr) ||
						tr.getMeta(CARRIES_ANCHORS_META) !== undefined,
				)
			)
				return null;
			const threads = threadsOf(newState);
			if (!threads) return null;
			const inline = new Map<string, number[]>();
			const incoming = transactions.some(isPasteOrDrop) ? arrived(newState.doc, inline) : [];
			brought = [];
			const kept = store && keptByTracking(transactions, key.getState(newState), newState);
			if (kept) return newState.tr.setMeta(key, kept);
			const tr = newState.tr;
			const copies = pasteComments(tr, transactions, threads, pastedComments.newId, inline);
			// Text can name a comment the document does not have: the copy then names none.
			if (!threads.length && !incoming.length) return tr.docChanged ? tr : null;
			const pasted = incoming.length ? [...(copies ?? threads), ...incoming] : copies;
			let current = pasted ?? threads;
			const candidates = transactions.some((item) => item.getMeta('uiEvent') === 'cut')
				? new Set<string>()
				: touched(transactions);
			if (candidates.size) {
				const remaining = anchored(tr.doc);
				const was = anchored(oldState.doc);
				const gone = new Set([...candidates].filter((id) => was.has(id) && !remaining.has(id)));
				const deleted = (comment: Comment) =>
					gone.has(comment.id) || (comment.parentId !== undefined && gone.has(comment.parentId));
				if (current.some(deleted)) current = current.filter((comment) => !deleted(comment));
			}
			if (current === threads) return null;
			if (store) return tr.setMeta(key, { next: current, previous: threads, inline });
			setCommentThreads(tr, current);
			// Tracked, the text stays and so does its comment.
			return pasted ? tr : tr.setMeta(DERIVED_TRANSACTION_META, true);
		},
	});
}
