import type { Node } from 'prosemirror-model';
import { Plugin, type Transaction } from 'prosemirror-state';
import { isHistoryTransaction } from 'prosemirror-history';
import { commentIdsFromNode } from './comment-anchors';
import { commentThreadsFromDoc, setCommentThreads } from './comment-history';
import type { Comment } from '../model';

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

/** Where a paste put its content in the document after `transactions`. */
function pastedRanges(transactions: readonly Transaction[]): { from: number; to: number }[] {
	const ranges: { from: number; to: number }[] = [];
	transactions.forEach((tr, at) => {
		if (tr.getMeta('uiEvent') !== 'paste') return;
		tr.steps.forEach((step, index) =>
			step.getMap().forEach((_from, _to, start, end) => {
				if (end <= start) return;
				let from = tr.mapping.slice(index + 1).map(start, 1);
				let to = tr.mapping.slice(index + 1).map(end, -1);
				for (const later of transactions.slice(at + 1)) {
					from = later.mapping.map(from, 1);
					to = later.mapping.map(to, -1);
				}
				if (to > from) ranges.push({ from, to });
			}),
		);
	});
	return ranges;
}

let pasteSerial = 0;

/**
 * Word copies a comment with copied text that holds all of its range, and leaves it behind when
 * only part of the range was copied. A pasted comment still anchored elsewhere is renamed to a
 * new comment with a copy of the thread, or taken off the pasted text.
 */
function pasteComments(tr: Transaction, transactions: readonly Transaction[], threads: Comment[]) {
	const ranges = pastedRanges(transactions);
	if (!ranges.length) return false;
	const doc = tr.doc;
	const inside = new Map<string, number>();
	for (const { from, to } of ranges) coverage(doc, from, to, inside);
	if (!inside.size) return false;
	const total = coverage(doc, 0, doc.content.size);
	const renamed = new Map<string, string | null>();
	for (const [id, count] of inside) {
		const outside = (total.get(id) ?? 0) - count;
		if (outside <= 0) continue;
		const thread = threads.find((comment) => comment.id === id);
		const copy = `dve-comment-paste-${Date.now().toString(36)}-${++pasteSerial}`;
		renamed.set(id, outside === count && thread ? copy : null);
	}
	if (!renamed.size) return false;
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
			if (!node.isText || !commentMark) return;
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
	for (const [id, copy] of renamed) {
		if (!copy) continue;
		for (const comment of threads)
			if (comment.id === id) copies.push({ ...comment, id: copy });
			else if (comment.parentId === id)
				copies.push({ ...comment, id: `${copy}-${comment.id}`, parentId: copy });
	}
	setCommentThreads(tr, [...threads, ...copies]);
	return true;
}

/**
 * Comments follow their text as Word's do. An edit that takes away the last of a comment's
 * anchors deletes the comment and its replies, in the same undo step (cut text keeps its comment,
 * which a paste puts back); a paste of text that holds a whole comment range copies the comment.
 */
export function commentLifecyclePlugin(): Plugin {
	return new Plugin({
		appendTransaction(transactions, oldState, newState) {
			if (
				!transactions.some((tr) => tr.docChanged) ||
				transactions.some((tr) => isHistoryTransaction(tr))
			)
				return null;
			const threads = commentThreadsFromDoc(newState.doc);
			if (!threads?.length) return null;
			const tr = newState.tr;
			let changed = pasteComments(tr, transactions, threads);
			const current = commentThreadsFromDoc(tr.doc) ?? threads;
			const candidates = transactions.some((item) => item.getMeta('uiEvent') === 'cut')
				? new Set<string>()
				: touched(transactions);
			if (candidates.size) {
				const remaining = anchored(tr.doc);
				const was = anchored(oldState.doc);
				const gone = new Set([...candidates].filter((id) => was.has(id) && !remaining.has(id)));
				const deleted = (comment: Comment) =>
					gone.has(comment.id) || (comment.parentId !== undefined && gone.has(comment.parentId));
				const next = current.filter((comment) => !deleted(comment));
				if (next.length !== current.length) {
					setCommentThreads(tr, next);
					changed = true;
				}
			}
			return changed ? tr : null;
		},
	});
}
