import type { Node } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { closeHistory } from 'prosemirror-history';
import { checkedCommentRuns } from '../comment-runs';
import type { Comment } from '../model';
import { jsonFields } from './json-values';
import { ListAttrStep } from './list-step';
import { parseJsonList } from './note-data';

/** Local history only. Yjs rooms keep independent thread records in their dedicated maps. */
export const commentHistoryAttributes = { commentThreads: { default: null } };

const REQUIRED = ['id', 'author', 'text'] as const;
const OPTIONAL = ['initials', 'date', 'parentId', 'contentXml', 'copiedFromId'] as const;

/** The comment in a list without what it cannot hold (a co-author's editor can write anything). */
export function checkedComments(value: unknown): Comment[] {
	const comment = value as Record<string, unknown> | null;
	if (!REQUIRED.every((key) => typeof comment?.[key] === 'string')) return [];
	const checked = jsonFields(comment!);
	for (const key of OPTIONAL)
		if (key in checked && typeof checked[key] !== 'string') delete checked[key];
	const lengths = checked.fixedParagraphs;
	if (
		lengths !== undefined &&
		!(
			Array.isArray(lengths) &&
			lengths.every((length) => Number.isSafeInteger(length) && length >= 0)
		)
	) {
		delete checked.fixedParagraphs;
		checked.textReadOnly = true;
	}
	if (checked.displayRuns !== undefined) {
		const runs = checkedCommentRuns(checked.displayRuns);
		if (runs) checked.displayRuns = runs;
		else delete checked.displayRuns;
	}
	if (checked.linksEdited !== true) delete checked.linksEdited;
	return [checked as unknown as Comment];
}

/** Undefined where the document holds no list, which leaves the comments of the prior model. */
export function commentThreadsFromDoc(doc: Node): Comment[] | undefined {
	const value = parseJsonList(doc.attrs.commentThreads);
	return Array.isArray(value) ? value.flatMap(checkedComments) : undefined;
}

export function setCommentThreads(tr: Transaction, comments: readonly Comment[]): boolean {
	if (!commentThreadsFromDoc(tr.doc)) return false;
	const value = JSON.stringify(comments);
	if (value !== tr.doc.attrs.commentThreads) tr.step(new ListAttrStep('commentThreads', value));
	return true;
}

/** Resolution and replies are their own undo events, separate from surrounding text edits. */
export function updateCommentThreads(view: EditorView, comments: readonly Comment[]): boolean {
	if (!view.editable) return false;
	const tr = view.state.tr;
	if (!setCommentThreads(tr, comments)) return false;
	if (tr.docChanged) view.dispatch(closeHistory(tr));
	return true;
}
