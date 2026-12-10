// Comments follow their text when a tracked change is resolved, as in Word 16 (measured through
// its COM object model: Revisions.AcceptAll, RejectAll and Revision.Accept): accepting a deletion,
// or rejecting an insertion, that takes all of a comment's range deletes the comment and its
// replies; one that takes part of the range keeps the comment on the text that is left.
import type { DocumentModel, TextRun } from './model';
import { documentRevisionBlockLists, mapDocumentRevisionParagraphs } from './document-paragraphs';

/** Every comment id anchored in the document's stories (body, parts, notes, text boxes). */
export function anchoredCommentIds(model: DocumentModel): Set<string> {
	const ids = new Set<string>();
	for (const blocks of documentRevisionBlockLists(model))
		for (const block of blocks) {
			const paragraphs =
				block.type === 'paragraph'
					? [block]
					: block.rows.flatMap((row) => row.flatMap((cell) => cell.paragraphs));
			for (const paragraph of paragraphs)
				for (const run of paragraph.runs) for (const id of run.commentIds ?? []) ids.add(id);
		}
	return ids;
}

/**
 * `after` without the comments whose anchors `before` held and `after` no longer does, nor their
 * replies. A comment that had no anchor to begin with (or whose anchor is outside the stories this
 * model holds) is left alone, as are the people part and the parts of the comments kept.
 */
export function dropUnanchoredComments(before: DocumentModel, after: DocumentModel): DocumentModel {
	if (!after.comments?.length || before === after) return after;
	const was = anchoredCommentIds(before);
	if (!was.size) return after;
	const remaining = anchoredCommentIds(after);
	const gone = new Set([...was].filter((id) => !remaining.has(id)));
	if (!gone.size) return after;
	// Replies go with their thread, however deep the chain.
	let grew = true;
	while (grew) {
		grew = false;
		for (const comment of after.comments)
			if (comment.parentId !== undefined && gone.has(comment.parentId) && !gone.has(comment.id)) {
				gone.add(comment.id);
				grew = true;
			}
	}
	const comments = after.comments.filter((comment) => !gone.has(comment.id));
	if (comments.length === after.comments.length) return after;
	if (![...gone].some((id) => remaining.has(id))) return { ...after, comments };
	// A reply still anchored after its thread went loses that anchor too.
	const strip = (run: TextRun): TextRun[] => {
		if (!run.commentIds?.some((id) => gone.has(id))) return [run];
		const { commentIds, ...rest } = run;
		const ids = commentIds.filter((id) => !gone.has(id));
		if (ids.length) return [{ ...rest, commentIds: ids }];
		// A zero-width anchor of the removed comments goes with them.
		return rest.text === '' && Object.keys(rest).length === 1 ? [] : [rest];
	};
	const stripped = mapDocumentRevisionParagraphs(after, (paragraph) => {
		if (!paragraph.runs.some((run) => run.commentIds?.some((id) => gone.has(id)))) return paragraph;
		const runs = paragraph.runs.flatMap(strip);
		return { ...paragraph, runs: runs.length ? runs : [{ text: '' }] };
	});
	return { ...stripped, comments };
}
