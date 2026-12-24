import { checkedCommentRuns, editedCommentRuns, newCommentFormat } from '../comment-runs';
import type { Comment, CommentDisplayRun } from '../model';
import { withCommentParagraphs } from '../comment-paragraphs';
import type { EditorView } from 'prosemirror-view';
import { closeHistory } from 'prosemirror-history';
import type { Node } from 'prosemirror-model';
import { TextSelection, type Transaction } from 'prosemirror-state';
import { commentIdsFromNode } from './comment-anchors';
import { subtreeSome } from './subtree-some';
import { hasInlineRunAttributes, setInlineRunFormatting } from './inline-formatting';
import { inlineNodeRun } from './run-adapter';
import { commentTargetRange } from './comment-selection';
import { commentThreadsFromDoc, setCommentThreads } from './comment-history';

let commentSerial = 0;
function nextCommentId(idGenerator?: (kind: string) => string): string {
	return idGenerator
		? idGenerator('comment')
		: `dve-comment-${Date.now().toString(36)}-${++commentSerial}`;
}

/**
 * Anchors a new comment to a selection, the word at the caret, or a textless point. `runs` are its
 * text with the formatting it has.
 */
export function addComment(
	view: EditorView,
	author: string,
	text: string,
	idGenerator?: (kind: string) => string,
	inlineElements = true,
	runs?: readonly CommentDisplayRun[],
): Comment | null {
	if (!view.editable || !view.state.schema.marks.comment) return null;
	const { from, to } = commentTargetRange(view.state.doc, view.state.selection);
	const id = nextCommentId(idGenerator);
	const { tr } = view.state;
	anchorComment(tr, from, to, id, inlineElements);
	if (!tr.docChanged) return null;
	const comment: Comment = {
		id,
		author,
		text,
		...newCommentFormat(text, runs),
		resolved: false,
	};
	const threads = commentThreadsFromDoc(view.state.doc);
	if (inlineElements && threads) setCommentThreads(tr, [...threads, comment]);
	view.dispatch(closeHistory(tr));
	return comment;
}

/** Puts a comment on `from..to`, or at a point where that is empty. */
function anchorComment(
	tr: Transaction,
	from: number,
	to: number,
	id: string,
	inlineElements = true,
): void {
	const { marks, nodes } = tr.doc.type.schema;
	if (from === to) {
		if (nodes.commentPoint && tr.doc.resolve(from).parent.isTextblock)
			tr.insert(from, nodes.commentPoint.create({ id }));
		return;
	}
	tr.doc.nodesBetween(from, to, (node, pos) => {
		if (!inlineElements && !node.isText) return;
		if (hasInlineRunAttributes(node)) {
			if (!inlineElements) return;
			const run = inlineNodeRun(node);
			if (run)
				setInlineRunFormatting(tr, pos, {
					...run,
					commentIds: [...new Set([...(run.commentIds ?? []), id])].sort(),
				});
			return;
		}
		if (!node.isText && node.type.name !== 'hardBreak') return;
		const start = Math.max(pos, from);
		const end = Math.min(pos + node.nodeSize, to);
		if (end > start) tr.addMark(start, end, marks.comment!.create({ ids: [id] }));
	});
}

/**
 * Puts the comments of `ids` that have an answer back on the text `before` has them on, where the
 * document of `tr` keeps the comment and no longer its place. `map` leads from `before` to `tr`.
 */
export function restoreCommentAnchors(
	tr: Transaction,
	before: Node,
	map: (pos: number, assoc: number) => number,
	ids: (id: string) => boolean = () => true,
): void {
	const threads = commentThreadsFromDoc(tr.doc) ?? [];
	const lost = new Set(
		threads.flatMap(({ parentId }) =>
			parentId && ids(parentId) && threads.some(({ id }) => id === parentId) ? [parentId] : [],
		),
	);
	if (!lost.size) return;
	tr.doc.descendants((node) => commentIdsFromNode(node).forEach((id) => lost.delete(id)));
	const places: [id: string, from: number, to: number][] = [];
	before.descendants((node, pos) => {
		for (const id of commentIdsFromNode(node)) {
			if (!lost.has(id)) continue;
			const from = map(pos, 1);
			places.push([id, from, Math.max(from, map(pos + node.nodeSize, -1))]);
		}
	});
	for (const id of lost) {
		const own = places.filter((place) => place[0] === id);
		const kept = own.filter(([, from, to]) => to > from);
		for (const [, from, to] of kept.length ? kept : own.slice(0, 1))
			anchorComment(tr, tr.mapping.map(from), tr.mapping.map(to), id);
	}
}

/** Removes one comment id from every anchor range that carries it. */
export function removeCommentAnchor(view: EditorView, id: string): void {
	if (!view.editable || !view.state.schema.marks.comment) return;
	const tr = withoutCommentAnchors(view.state.tr, new Set([id]));
	if (tr.docChanged) view.dispatch(closeHistory(tr));
}

/** Delete local thread metadata and anchors in one undoable transaction. */
export function removeCommentThread(view: EditorView, id: string): boolean {
	if (!view.editable) return false;
	const threads = commentThreadsFromDoc(view.state.doc);
	if (!threads) return false;
	const tr = withoutCommentAnchors(view.state.tr, new Set([id]));
	setCommentThreads(tr, deleteComment(threads, id));
	if (tr.docChanged) view.dispatch(closeHistory(tr));
	return true;
}

/** Takes the comments `ids` off everything in `from..to`, the whole document by default. */
export function withoutCommentAnchors(
	tr: Transaction,
	ids: ReadonlySet<string>,
	from = 0,
	to = tr.doc.content.size,
): Transaction {
	const done = tr.steps.length;
	const others = (id: string) => !ids.has(id);
	tr.doc.nodesBetween(from, to, (node, pos) => {
		const start = tr.mapping.slice(done).map(pos);
		if (node.type.name === 'commentPoint') {
			if (ids.has(node.attrs.id)) tr.delete(start, start + node.nodeSize);
			return;
		}
		if (hasInlineRunAttributes(node)) {
			const run = inlineNodeRun(node);
			if (run?.commentIds && !run.commentIds.every(others)) {
				const remaining = run.commentIds.filter(others);
				delete run.commentIds;
				if (remaining.length) run.commentIds = remaining;
				setInlineRunFormatting(tr, start, run);
			}
		}
		if (!node.isInline) return;
		for (const mark of node.marks) {
			if (mark.type.name !== 'comment' || (mark.attrs.ids as string[]).every(others)) continue;
			const remaining = (mark.attrs.ids as string[]).filter(others);
			tr.removeMark(start, start + node.nodeSize, mark);
			if (remaining.length)
				tr.addMark(start, start + node.nodeSize, mark.type.create({ ids: remaining }));
		}
	});
	return tr;
}

export function deleteComment(comments: Comment[], id: string): Comment[] {
	return comments.filter((comment) => comment.id !== id && comment.parentId !== id);
}
export function resolveComment(comments: Comment[], id: string, resolved: boolean): Comment[] {
	return comments.map((comment) => (comment.id === id ? { ...comment, resolved } : comment));
}
export function replyToComment(
	comments: Comment[],
	parentId: string,
	author: string,
	text: string,
	idGenerator?: (kind: string) => string,
	runs?: readonly CommentDisplayRun[],
): Comment[] {
	const id = nextCommentId(idGenerator);
	return [...comments, { id, author, text, ...newCommentFormat(text, runs), parentId }];
}

/** Edit one author's own text, without replacing the thread, anchor or identity. `runs` are the
 * new text with its formatting; without them it takes that of the text around each change.
 * A stale draft must never overwrite another editor's update. */
export function editCommentText(
	comment: Comment,
	author: string,
	previous: string,
	text: string,
	runs?: readonly CommentDisplayRun[],
): Comment | undefined {
	const formatted = runs && checkedCommentRuns(runs);
	if (
		!author ||
		author !== comment.author ||
		comment.text !== previous ||
		comment.textReadOnly ||
		comment.contentXml ||
		!text.trim() ||
		(previous === text && !formatted)
	)
		return;
	const next = withCommentParagraphs(comment, text);
	if (!next) return;
	const before = formatted ?? comment.displayRuns;
	if (before) next.displayRuns = editedCommentRuns(before, next.text);
	if (formatted && [...formatted, ...(comment.displayRuns ?? [])].some((run) => run.link))
		next.linksEdited = true;
	return next;
}

/** Comment ids anchored at the selection, in stable order (replies are not anchored). */
export function commentIdsAtSelection(view: EditorView): string[] {
	const { from, to, empty } = view.state.selection;
	const ids: string[] = [];
	view.state.doc.nodesBetween(
		empty ? Math.max(0, from - 1) : from,
		empty ? Math.min(view.state.doc.content.size, from + 1) : to,
		(node) => {
			for (const id of commentIdsFromNode(node)) if (!ids.includes(id)) ids.push(id);
		},
	);
	return ids;
}

const holdsComment = subtreeSome((node) => commentIdsFromNode(node).length > 0);

/** Whether the document anchors any comment; after an edit it reads only the changed blocks. */
export function hasCommentAnchors(view: EditorView): boolean {
	return holdsComment(view.state.doc);
}

const commentAnchorsCache = new WeakMap<object, Array<{ id: string; from: number }>>();

/** Where each comment's anchored text starts, in document order. */
export function commentAnchors(view: EditorView): Array<{ id: string; from: number }> {
	const doc = view.state.doc;
	const cached = commentAnchorsCache.get(doc);
	if (cached) return cached;
	const seen = new Set<string>();
	const anchors: Array<{ id: string; from: number }> = [];
	doc.descendants((node, pos) => {
		for (const id of commentIdsFromNode(node))
			if (!seen.has(id)) {
				seen.add(id);
				anchors.push({ id, from: pos });
			}
	});
	commentAnchorsCache.set(doc, anchors);
	return anchors;
}

/**
 * Review > Previous / Next Comment: moves the caret to the start of the neighbouring commented
 * text, wrapping around. Returns the comment id it landed on, or null when there are none.
 */
export function goToComment(view: EditorView, direction: 'previous' | 'next'): string | null {
	const anchors = commentAnchors(view);
	if (!anchors.length) return null;
	const here = view.state.selection.from;
	const target =
		direction === 'next'
			? (anchors.find((anchor) => anchor.from > here) ?? anchors[0]!)
			: ([...anchors].reverse().find((anchor) => anchor.from < here) ?? anchors.at(-1)!);
	view.dispatch(
		view.state.tr.setSelection(TextSelection.create(view.state.doc, target.from)).scrollIntoView(),
	);
	view.focus();
	return target.id;
}
